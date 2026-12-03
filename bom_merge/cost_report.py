# -*- coding: utf-8 -*-
"""
同料號不同成本報告
==================

依 email 需求欄位 (P/N, description, LT, MOQ, Cost M1.., Unit Price, QTY, Vendor code, Stock, Status,
Whereused) 輸出, 並只列出「同一料號有多個不同成本」的料號:

  * BOM 間: 同料號在不同 BOM (機種) 的單價不同
  * 期別間: 成本資料中同料號在 M1, M2, M3… (或 S1~S4) 的成本不同

每個料號計算「價差影響 (USD/台)」= Σ 各機種 QTY × (該機種單價 − 最低單價),
代表若統一採最低價, 各機種每台合計可降低的成本, 用來排序優先處理順序。
"""
from __future__ import annotations

import datetime as dt
import os
from collections import OrderedDict, defaultdict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill
from openpyxl.utils import get_column_letter

import bom_merge as bm

LOW_FILL = PatternFill("solid", fgColor="C6EFCE")    # 最低價
HIGH_FILL = PatternFill("solid", fgColor="F8CBAD")   # 最高價
GROUP_FILLS = [PatternFill("solid", fgColor="1F4E78"), PatternFill("solid", fgColor="833C0B"),
               PatternFill("solid", fgColor="375623"), PatternFill("solid", fgColor="7030A0")]
BAND_FILL = PatternFill("solid", fgColor="F2F2F2")
NUM_FMT = "0.0000####"


def _spread(vals):
    if len(vals) < 2:
        return None, None, None
    lo, hi = min(vals), max(vals)
    return lo, hi, (100 * (hi - lo) / lo if lo else None)


def cost_variants(boms, merged, periods, costs, master):
    """找出同料號多個成本的料號, 回傳 list[dict] (依影響金額由大到小)"""
    price_by: dict[str, OrderedDict] = defaultdict(OrderedDict)
    for b in boms:
        for ln in b.lines:
            if ln.price in (None, 0):  # 0 / 空白 = 未填, 列在資料缺漏, 不視為一種成本
                continue
            lst = price_by[ln.pn].setdefault(b.model, [])
            if ln.price not in lst:
                lst.append(ln.price)
    out = []
    for r in merged:
        pn = r["pn"]
        bp = price_by.get(pn, OrderedDict())
        bvals = sorted({v for lst in bp.values() for v in lst})
        pc = OrderedDict((p, costs[pn][p]) for p in periods if costs.get(pn, {}).get(p) is not None)
        pvals = sorted(set(pc.values()))
        bom_diff, per_diff = len(bvals) > 1, len(pvals) > 1
        if not (bom_diff or per_diff):
            continue
        b_lo, b_hi, b_pct = _spread(bvals)
        p_lo, p_hi, p_pct = _spread(pvals)
        impact_by_model = OrderedDict()
        if bom_diff:
            for m, lst in bp.items():
                impact_by_model[m] = (r["qty"].get(m) or 0) * (max(lst) - b_lo)
        impact_period = (sum(r["qty"].values()) * (p_hi - p_lo)) if per_diff else 0.0
        mrec = master.get(pn, {})
        src = "、".join(s for s, f in (("BOM 間", bom_diff), ("期別間", per_diff)) if f)
        out.append(dict(
            pn=pn, desc=r["desc"], lt=mrec.get("lt", r["lt"]), moq=mrec.get("moq", r["moq"]), price=r["price"],
            qty=r["qty"], models=r["models"], vendor=mrec.get("vendor"), stock=mrec.get("stock"),
            status=mrec.get("status"), source=src, bom_prices=bp, period_costs=pc,
            n_costs=len(set(bvals) | set(pvals)),
            b_lo=b_lo, b_hi=b_hi, b_pct=b_pct, p_lo=p_lo, p_hi=p_hi, p_pct=p_pct,
            impact_by_model=impact_by_model, impact_bom=sum(impact_by_model.values()),
            impact_period=impact_period,
        ))
    out.sort(key=lambda d: (-(d["impact_bom"] + d["impact_period"]), bm.natural_key(d["pn"])))
    return out


def model_impact(boms, variants):
    """各機種: BOM 成本、含差異料號數、高於最低價料號數、若統一最低價可降成本"""
    rows = []
    for b in boms:
        total = sum(l.amt or 0 for l in b.lines)
        used = [v for v in variants if b.model in v["bom_prices"] and v["b_lo"] is not None]
        higher = [v for v in used if v["impact_by_model"].get(b.model, 0) > 1e-12]
        save = sum(v["impact_by_model"].get(b.model, 0) for v in used)
        rows.append(dict(model=b.model, bom_cost=total, n_diff=len(used), n_higher=len(higher),
                         saving=save, pct=(100 * save / total if total else None)))
    return rows


def fmt_qty(qty: dict, models):
    vals = [bm.round_qty(qty[m]) for m in models if m in qty]
    if vals and all(v == vals[0] for v in vals):
        return vals[0]
    return "; ".join(f"{m}: {bm.round_qty(qty[m])}" for m in models if m in qty)


def fmt_prices(bp: dict) -> str:
    """{LLC7813:[0.0006], LLC7816:[0.008], LLC7817:[0.008]} → 'LLC7813: 0.0006 / LLC7816, LLC7817: 0.008'"""
    by_val = OrderedDict()
    for m, lst in bp.items():
        for v in lst:
            by_val.setdefault(v, []).append(m)
    return " / ".join(f"{', '.join(ms)}: {v:.6g}" for v, ms in sorted(by_val.items()))


def mail_draft(boms, variants, impacts, n_parts, periods, top=5, recipient: str = "") -> str:
    """分析摘要文字, 可直接貼到 email; recipient 有填時加上稱謂與結尾"""
    models = [b.model for b in boms]
    nb = sum(1 for v in variants if "BOM" in v["source"])
    npd = sum(1 for v in variants if "期別" in v["source"])
    lines = [
        f"附件為 {len(models)} 個 BOM ({', '.join(models)}) 整併後的「同料號不同成本」報告, 重點如下:",
        "",
        f"1. 料號總數 (去重) {n_parts} 個, 其中 {len(variants)} 個料號有多個不同成本:",
        f"   - BOM 間單價不一致: {nb} 個",
    ]
    if periods:
        lines.append(f"   - 期別間 ({periods[0]}~{periods[-1]}) 成本不同: {npd} 個")
    else:
        lines.append("   - 期別成本 (M1/M2/M3 或 S1~S4) 尚待提供成本資料後補上")
    tops = sorted((v for v in variants if v["impact_bom"] > 0), key=lambda v: -v["impact_bom"])[:top]
    if tops:
        lines += ["", f"2. 價差影響最大的前 {len(tops)} 項 (若統一採最低價, 各機種每台合計可降):"]
        for i, v in enumerate(tops, 1):
            lines.append(f"   {i}) {v['pn']} {v['desc'][:40]}")
            lines.append(f"      {fmt_prices(v['bom_prices'])}  → 影響 {v['impact_bom']:.4f} USD/台")
    lines += ["", "3. 各機種若統一採最低價可降低的成本:"]
    for r in impacts:
        if r["saving"] > 0:
            pct = f"{r['pct']:.2f}%" if r["pct"] is not None else "—"
            lines.append(f"   - {r['model']}: {r['saving']:.4f} USD/台 ({pct}), "
                         f"{r['n_higher']} 個料號高於最低價")
    lines += ["", "以上差異請協助確認正確成本, 謝謝。"]
    if recipient.strip():
        lines = [f"Dear {recipient.strip()},", ""] + lines + ["", "Best Regards"]
    return "\n".join(lines)


# --------------------------------------------------------------------------
def _hdr(ws, row, cols_groups):
    """兩層表頭: cols_groups = [(群組名, [欄名...]), ...]"""
    c = 1
    for gi, (gname, cols) in enumerate(cols_groups):
        fill = GROUP_FILLS[gi % len(GROUP_FILLS)]
        ws.cell(row, c, gname)
        if len(cols) > 1:
            ws.merge_cells(start_row=row, start_column=c, end_row=row, end_column=c + len(cols) - 1)
        for j, name in enumerate(cols):
            for rr, val in ((row, None), (row + 1, name)):
                cell = ws.cell(rr, c + j)
                if val is not None:
                    cell.value = val
                cell.fill = fill
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = bm.BORDER
        c += len(cols)
    ws.row_dimensions[row + 1].height = 30
    return c - 1


def write_cost_report(out_path, boms, merged, periods, costs, master, lt_note=""):
    models = [b.model for b in boms]
    variants = cost_variants(boms, merged, periods, costs, master)
    impacts = model_impact(boms, variants)
    wb = openpyxl.Workbook()

    # ================= 報告摘要 =================
    ws = wb.active
    ws.title = "報告摘要"
    ws["A1"] = "BOM 同料號不同成本報告"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A2"] = f"產出時間: {dt.datetime.now():%Y-%m-%d %H:%M}　　BOM: {', '.join(models)}"
    ws["A2"].font = Font(color="666666")
    nb = sum(1 for v in variants if "BOM" in v["source"])
    npd = sum(1 for v in variants if "期別" in v["source"])
    kpis = [("料號總數 (去重)", len(merged)), ("同料號多成本 料號數", len(variants)),
            ("　其中 BOM 間單價不一致", nb),
            ("　其中 期別間成本不同", npd if periods else "未提供成本資料"),
            ("若統一最低價, 各機種每台合計可降 (USD)", round(sum(r["saving"] for r in impacts), 6))]
    r = 4
    for k, v in kpis:
        ws.cell(r, 1, k).font = Font(bold=True)
        ws.cell(r, 2, v)
        r += 1
    r += 1
    ws.cell(r, 1, "各機種影響").font = Font(bold=True, size=12)
    r += 1
    head = ["機種", "BOM 成本 (USD)", "含差異料號數", "高於最低價料號數", "統一最低價可降 (USD/台)", "佔 BOM %"]
    for j, h in enumerate(head, 1):
        ws.cell(r, j, h)
    for c in ws[r][:len(head)]:
        c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), bm.HDR_FILL, bm.BORDER
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for im in impacts:
        r += 1
        for j, v in enumerate([im["model"], im["bom_cost"], im["n_diff"], im["n_higher"], im["saving"],
                               im["pct"]], 1):
            cell = ws.cell(r, j, v)
            cell.border = bm.BORDER
            if j in (2, 5):
                cell.number_format = "0.0000"
            if j == 6:
                cell.number_format = "0.00"
    r += 2
    ws.cell(r, 1, "價差影響前 10 大料號").font = Font(bold=True, size=12)
    r += 1
    head = ["P/N", "description", "差異來源", "各 BOM 單價", "差距 %", "價差影響 (USD/台)"]
    for j, h in enumerate(head, 1):
        ws.cell(r, j, h)
    for c in ws[r][:len(head)]:
        c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), bm.HDR_FILL, bm.BORDER
    for v in variants[:10]:
        r += 1
        vals = [v["pn"], v["desc"], v["source"], fmt_prices(v["bom_prices"]) if v["b_lo"] else "",
                v["b_pct"] if v["b_pct"] is not None else v["p_pct"], v["impact_bom"] + v["impact_period"]]
        for j, val in enumerate(vals, 1):
            cell = ws.cell(r, j, val)
            cell.border = bm.BORDER
        ws.cell(r, 5).number_format = "0.0"
        ws.cell(r, 6).number_format = "0.0000"
    r += 2
    ws.cell(r, 1, "分析摘要 (可直接貼到 email)").font = Font(bold=True, size=12)
    for line in mail_draft(boms, variants, impacts, len(merged), periods).split("\n"):
        r += 1
        ws.cell(r, 1, line)
    r += 2
    for note in ["說明:",
                 "・BOM 間: 同一料號在不同 BOM 的單價不同; 期別間: 成本資料中同料號在不同月份 / 季別成本不同。",
                 "・價差影響 (USD/台) = Σ 各機種 QTY × (該機種單價 − 最低單價), 即統一採最低價時各機種每台合計可降低的成本。",
                 "・單價為 0 或空白視為未填, 不列入比較 (請見整併報表『資料缺漏』)。",
                 f"・{lt_note}" if lt_note else ""]:
        r += 1
        ws.cell(r, 1, note).font = Font(color="666666")
    bm.set_widths(ws, [40, 50, 14, 50, 14, 16])

    # ================= 同料號不同成本 (mail 格式) =================
    wd = wb.create_sheet("同料號不同成本")
    cost_cols = [f"Cost {p}" for p in periods] or ["Cost M1", "Cost M2", "Cost M3"]
    mail_cols = (["P/N", "description", "LT(周)", "MOQ(pcs)"] + cost_cols
                 + ["Unit Price", "QTY", "Vendor code", "Stock", "Status", "Whereused"])
    ana_cols = ["差異來源", "成本種類數", "最低單價", "最高單價", "差距 %", "價差影響 (USD/台)", "期別波動 %"]
    model_cols = [f"單價 {m}" for m in models]
    groups = [("Mail 需求欄位", mail_cols), ("差異分析", ana_cols), ("各 BOM 單價 (綠=最低, 紅=最高)", model_cols)]
    ncol = _hdr(wd, 1, groups)
    c_cost0 = 5
    c_ana0 = len(mail_cols) + 1
    c_mod0 = c_ana0 + len(ana_cols)
    for v in variants:
        row = ([v["pn"], v["desc"], v["lt"], v["moq"]]
               + ([v["period_costs"].get(p) for p in periods] if periods else [None] * 3)
               + [v["price"], fmt_qty(v["qty"], models), v["vendor"], v["stock"], v["status"],
                  ",".join(v["models"])]
               + [v["source"], v["n_costs"], v["b_lo"] if v["b_lo"] is not None else v["p_lo"],
                  v["b_hi"] if v["b_hi"] is not None else v["p_hi"], v["b_pct"],
                  v["impact_bom"] if v["b_lo"] is not None else None, v["p_pct"]]
               + [(v["bom_prices"][m][0] if len(v["bom_prices"].get(m, [])) == 1
                   else ", ".join(f"{x:.6g}" for x in v["bom_prices"][m]) if m in v["bom_prices"] else None)
                  for m in models])
        wd.append(row)
        rr = wd.max_row
        for cell in wd[rr]:
            cell.border = bm.BORDER
        # 最低 / 最高標色
        if v["b_lo"] is not None:
            for j, m in enumerate(models):
                lst = v["bom_prices"].get(m)
                if not lst:
                    continue
                cell = wd.cell(rr, c_mod0 + j)
                cell.number_format = NUM_FMT
                if max(lst) == v["b_hi"]:
                    cell.fill = HIGH_FILL
                elif min(lst) == v["b_lo"]:
                    cell.fill = LOW_FILL
        if v["p_lo"] is not None:
            for j, p in enumerate(periods):
                cv = v["period_costs"].get(p)
                cell = wd.cell(rr, c_cost0 + j)
                if cv == v["p_hi"]:
                    cell.fill = HIGH_FILL
                elif cv == v["p_lo"]:
                    cell.fill = LOW_FILL
        st = (v["status"] or "").upper()
        if st:
            wd.cell(rr, len(mail_cols) - 1).fill = bm.STATUS_FILL.get(st, bm.BAD_FILL)
        for col in list(range(c_cost0, c_cost0 + len(cost_cols))) + [c_cost0 + len(cost_cols),
                                                                     c_ana0 + 2, c_ana0 + 3, c_ana0 + 5]:
            wd.cell(rr, col).number_format = NUM_FMT
        wd.cell(rr, c_ana0 + 4).number_format = "0.0"
        wd.cell(rr, c_ana0 + 6).number_format = "0.0"
    wd.freeze_panes = "C3"
    wd.auto_filter.ref = f"A2:{get_column_letter(ncol)}{max(wd.max_row, 2)}"
    bm.set_widths(wd, [15, 48, 8, 10] + [11] * len(cost_cols) + [11, 14, 13, 10, 11, 30]
                  + [11, 9, 11, 11, 9, 13, 10] + [12] * len(models))

    # ================= 成本明細 (每個來源一列) =================
    wl = wb.create_sheet("成本明細")
    wl.append(["P/N", "description", "來源類型", "來源", "成本 / 單價", "與最低差", "差距 %", "QTY",
               "價差影響 (USD/台)", "標記"])
    band = False
    for v in variants:
        band = not band
        entries = []
        if v["b_lo"] is not None:
            for m, lst in v["bom_prices"].items():
                for x in lst:
                    q = v["qty"].get(m)
                    entries.append(("BOM", m, x, v["b_lo"], v["b_hi"], bm.round_qty(q), (q or 0) * (x - v["b_lo"])))
        if v["p_lo"] is not None:
            for p, x in v["period_costs"].items():
                entries.append(("期別", p, x, v["p_lo"], v["p_hi"], None, None))
        for typ, srcn, x, lo, hi, q, imp in entries:
            wl.append([v["pn"], v["desc"], typ, srcn, x, x - lo, (100 * (x - lo) / lo) if lo else None, q, imp,
                       "最高" if x == hi else "最低" if x == lo else ""])
            rr = wl.max_row
            for cell in wl[rr]:
                cell.border = bm.BORDER
                if band:
                    cell.fill = BAND_FILL
            wl.cell(rr, 5).number_format = NUM_FMT
            wl.cell(rr, 6).number_format = NUM_FMT
            wl.cell(rr, 7).number_format = "0.0"
            wl.cell(rr, 9).number_format = NUM_FMT
            if x == hi:
                wl.cell(rr, 10).fill = HIGH_FILL
            elif x == lo:
                wl.cell(rr, 10).fill = LOW_FILL
    bm.style_header(wl)  # 填完資料後再設定 (避免凍結窗格產生空白列)
    bm.set_widths(wl, [15, 48, 9, 22, 12, 12, 9, 10, 14, 7])

    wb.save(out_path)
    return variants, impacts
