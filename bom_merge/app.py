# -*- coding: utf-8 -*-
"""
BOM 整併視覺化儀表板 (Streamlit)

啟動:  streamlit run app.py      (或雙擊 start_app.bat)
瀏覽器會自動開啟 http://localhost:8501

功能
  * 一次上傳 / 指定資料夾讀取任意數量的 BOM (xlsx / xls), 可勾選要比較的機種
  * 總覽: 各機種成本 (依物料類別堆疊)、料號共用程度
  * 共用性: 機種 × 機種共用料熱圖、Where-used 矩陣、各機種獨有料
  * 機種比較: 任選兩機種, 看成本差異來源與逐料號差異
  * 料號查詢: 單一料號在各機種的用量 / 價格 / LT / MOQ / 成本趨勢
  * 交期與風險: 長交期料、EOL / Uncertain 料
  * 差異與缺漏: 各 BOM 不一致與資料缺漏
  * 下載: Excel 整併報表與成本 / 物料主檔範本
"""
from __future__ import annotations

import io
import os
import tempfile

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

import bom_merge as bm
import cost_report as cr

st.set_page_config(page_title="BOM 整併分析", page_icon="📊", layout="wide")
APP_VERSION = "1.0.0"

HELP_MD = """
**1. 加入 BOM**　左側「上傳檔案」拖曳多個 BOM (xlsx / xls)，或選「本機資料夾」指定放 BOM 的資料夾。
程式依表頭名稱辨識欄位 (P/N / MiTAC PN、LT / L/T、Unit Price… 皆可)，機種名稱取自檔名中的 `LLCxxxx`。

**2. (選用) 補充資料**　「輔助資料」可上傳：
- 成本資料：`P/N | M1 | M2 | M3…` (或 S1~S4)，用來比對同料號不同期別的成本
- 物料主檔：`P/N | Vendor code | Stock | Status`
- 還沒有這兩個檔？先載入 BOM，到「資料表與下載」分頁下載已預填料號的範本

**3. 看結果**　最重要的是「同料號不同成本」分頁：列出同料號多個成本、價差影響排序，可下載 Excel 報告。

**4. 設定**　BOM 的 LT 預設為「天」並換算成周；若已是周請在「設定」切換。

資料只在這台電腦上處理，不會上傳到任何地方。關閉黑色視窗即結束程式。
"""

# ---------------------------------------------------------------- 配色 (固定順序, 不循環)
SERIES = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
OTHER_COLOR = "#a6a6a6"
SEQ_BLUE = [[0, "#eef5fe"], [0.25, "#9dc8f7"], [0.5, "#519ced"], [0.75, "#2370cd"], [1, "#0e3d7e"]]
STATUS_COLOR = {"MP": "#0aac23", "Uncertain": "#fbb315", "EOL": "#dc3c3d", "未提供": "#c2c2c2"}
DIV_UP, DIV_DOWN = "#ec4647", "#257de0"  # 成本增加 / 減少


def style_fig(fig, height=None, legend=True):
    fig.update_layout(
        margin=dict(l=10, r=10, t=30, b=10),
        font=dict(family='system-ui, -apple-system, "Segoe UI", "Microsoft JhengHei", sans-serif', size=13),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, title=None) if legend else None,
        showlegend=legend,
        bargap=0.35,
        hoverlabel=dict(font_size=13),
    )
    fig.update_xaxes(showgrid=False, linecolor="#c2c2c2")
    fig.update_yaxes(gridcolor="rgba(128,128,128,0.18)", zeroline=False)
    if height:
        fig.update_layout(height=height)
    return fig


def show(fig, key=None):
    # 標題放在圖外 (避免與圖例重疊)
    t = fig.layout.title.text
    if t:
        st.markdown(f"**{t}**")
        fig.update_layout(title=None)
    st.plotly_chart(fig, width="stretch", key=key, config={"displaylogo": False})


COLS = {"pn": "P/N", "nc12": "12NC", "desc": "Description", "category": "細類", "cat": "大類",
        "lt": "LT(周)", "moq": "MOQ(pcs)", "price": "Unit Price", "n_models": "使用機種數",
        "whereused": "Whereused", "vendor": "Vendor code", "stock": "Stock", "status": "Status",
        "maker": "Maker", "diff_fields": "BOM 不一致", "missing": "缺漏 / 異常"}


def table(df, height=None, **kw):
    """以中文欄名顯示資料表; 數值欄最多 6 位有效數字"""
    d = df.rename(columns=COLS)
    cfg = {c: st.column_config.NumberColumn(format="%.6g") for c in d.columns
           if pd.api.types.is_float_dtype(d[c])}
    cfg.update(kw.pop("column_config", {}))
    st.dataframe(d, hide_index=True, width="stretch", column_config=cfg, **({"height": height} if height else {}), **kw)


# ---------------------------------------------------------------- 讀取 (有快取)
@st.cache_data(show_spinner=False)
def load_bom_items(items: tuple, lt_div: int):
    """items: ((檔名, bytes), ...) → (boms, errors)"""
    tmp = tempfile.mkdtemp(prefix="bomapp_")
    paths = []
    for name, data in items:
        p = os.path.join(tmp, os.path.basename(name))
        with open(p, "wb") as f:
            f.write(data)
        paths.append(p)
    paths.sort(key=lambda s: bm.natural_key(os.path.basename(s)))
    errors = []
    boms = bm.load_boms(paths, lt_div, on_error=lambda f, e: errors.append(f"{os.path.basename(f)}: {e}"))
    return boms, errors


@st.cache_data(show_spinner=False)
def load_aux(name: str, data: bytes, kind: str, period: str):
    tmp = tempfile.mkdtemp(prefix="bomaux_")
    p = os.path.join(tmp, os.path.basename(name))
    with open(p, "wb") as f:
        f.write(data)
    return bm.load_cost(p, period) if kind == "cost" else bm.load_master(p)


def read_folder(folder: str):
    files = bm.collect_bom_files([folder])
    out = []
    for f in files:
        with open(f, "rb") as fh:
            out.append((os.path.basename(f), fh.read()))
    return tuple(out)


# ---------------------------------------------------------------- 資料框
def build_frames(boms, merged, models, periods, costs, master):
    # 每機種每料號一列 (同 BOM 內重複料號加總)
    rows = []
    for b in boms:
        agg = {}
        for ln in b.lines:
            a = agg.setdefault(ln.pn, dict(model=b.model, pn=ln.pn, desc=ln.desc, lt=ln.lt, moq=ln.moq,
                                           price=ln.price, qty=0.0, amt=0.0, maker=ln.maker))
            a["qty"] += ln.qty or 0
            a["amt"] += ln.amt if ln.amt is not None else (ln.qty or 0) * (ln.price or 0)
        rows += agg.values()
    lines = pd.DataFrame(rows)
    lines["category"] = lines["desc"].map(bm.category)

    prow = []
    for r in merged:
        m = master.get(r["pn"], {})
        c = costs.get(r["pn"], {})
        d = dict(pn=r["pn"], nc12=r["nc12"], desc=r["desc"], category=bm.category(r["desc"]),
                 lt=m.get("lt", r["lt"]), moq=m.get("moq", r["moq"]), price=r["price"],
                 n_models=len(r["models"]), whereused=",".join(r["models"]),
                 vendor=m.get("vendor"), stock=m.get("stock"), status=m.get("status"), maker=r["maker"],
                 diff_fields="、".join(bm.FIELD_NAME[f] for f in r["diff"]),
                 missing="、".join(bm.check_missing(r, m, c, bool(costs), bool(master))))
        for p in periods:
            d[f"Cost {p}"] = c.get(p)
        for md in models:
            d[f"QTY {md}"] = bm.round_qty(r["qty"].get(md))
        prow.append(d)
    parts = pd.DataFrame(prow)
    return lines, parts


# 大類顏色固定 (跟著類別走, 不因篩選而改變)
GROUP_COLORS = {g: (OTHER_COLOR if g == "其他" else SERIES[i]) for i, g in enumerate(bm.GROUP_ORDER)}


# ================================================================ 側邊欄
st.sidebar.title("📊 BOM 整併分析")
with st.sidebar.expander("❓ 使用說明"):
    st.markdown(HELP_MD)
    st.caption(f"版本 {APP_VERSION}")
src = st.sidebar.radio("BOM 來源", ["上傳檔案", "本機資料夾"], horizontal=True)
items: tuple = ()
if src == "上傳檔案":
    ups = st.sidebar.file_uploader("拖曳多個 BOM 檔 (xlsx / xls)", type=["xlsx", "xlsm", "xls"],
                                   accept_multiple_files=True)
    items = tuple((u.name, u.getvalue()) for u in ups or [])
else:
    folder = st.sidebar.text_input("資料夾路徑", value=os.path.abspath("BOM"))
    if folder and os.path.isdir(folder):
        items = read_folder(folder)
        st.sidebar.caption(f"找到 {len(items)} 個 BOM 檔")
    elif folder:
        st.sidebar.warning("資料夾不存在")

with st.sidebar.expander("輔助資料 (選用)", expanded=False):
    cost_up = st.file_uploader("成本資料 (M1, M2… / S1~S4)", type=["xlsx", "xls"], key="cost")
    master_up = st.file_uploader("物料主檔 (Vendor code / Stock / Status)", type=["xlsx", "xls"], key="master")
with st.sidebar.expander("設定", expanded=False):
    lt_unit = st.radio("BOM 的 LT 單位", ["天 (換算為周)", "周"], index=0)
    period = st.radio("成本期別", ["月 (M)", "季 (S)"], index=0, horizontal=True)
lt_div = 7 if lt_unit.startswith("天") else 1
period_mode = "S" if period.startswith("季") else "M"

if not items:
    st.title("BOM 整併分析")
    st.info("👈 請在左側上傳 BOM 檔，或指定 BOM 資料夾。可一次加入任意數量的 BOM 進行比較。")
    st.markdown(HELP_MD)
    st.stop()

with st.spinner(f"讀取 {len(items)} 個 BOM…"):
    all_boms, errors = load_bom_items(items, lt_div)
for e in errors:
    st.sidebar.error(f"略過 {e}")
if not all_boms:
    st.error("沒有可用的 BOM")
    st.stop()

all_models = [b.model for b in all_boms]
sel_models = st.sidebar.multiselect("要比較的機種", all_models, default=all_models)
if not sel_models:
    st.warning("請至少選擇一個機種")
    st.stop()
boms = [b for b in all_boms if b.model in sel_models]

periods, costs = load_aux(cost_up.name, cost_up.getvalue(), "cost", period_mode) if cost_up else ([], {})
master = load_aux(master_up.name, master_up.getvalue(), "master", period_mode) if master_up else {}

models, merged, diffs = bm.merge(boms)
lines, parts = build_frames(boms, merged, models, periods, costs, master)
N = len(models)

lines["cat"] = lines["category"].map(bm.group)
parts["cat"] = parts["category"].map(bm.group)
# 堆疊順序: 金額大的大類在下
_tot = lines.groupby("cat")["amt"].sum()
CAT_ORDER = [g for g in sorted(_tot.index, key=lambda g: (g == "其他", -_tot[g]))]
CAT_COLORS = GROUP_COLORS

bom_cost = lines.groupby("model")["amt"].sum().reindex(models)

# ================================================================ 主畫面
st.title("BOM 整併分析")
k = st.columns(5)
k[0].metric("BOM 數", N)
k[1].metric("料號總數 (去重)", len(parts))
k[2].metric("全機種共用料", int((parts["n_models"] == N).sum()))
k[3].metric("各 BOM 不一致", len(diffs))
k[4].metric("資料缺漏料號", int((parts["missing"] != "").sum()))

tabs = st.tabs(["總覽", "同料號不同成本", "共用性", "機種比較", "料號查詢", "交期與風險", "差異與缺漏", "資料表與下載"])

# ---------------------------------------------------------------- 總覽
with tabs[0]:
    c1, c2 = st.columns([3, 2])
    with c1:
        g = lines.groupby(["model", "cat"], as_index=False)["amt"].sum()
        fig = px.bar(g, x="model", y="amt", color="cat", category_orders={"model": models, "cat": CAT_ORDER},
                     color_discrete_map=CAT_COLORS, labels={"model": "機種", "amt": "成本 (USD)", "cat": "類別"},
                     title="各機種 BOM 成本 (USD) — 依物料大類")
        fig.update_traces(marker_line_width=1, marker_line_color="rgba(255,255,255,0.9)",
                          hovertemplate="%{x}<br>%{fullData.name}: %{y:,.3f} USD<extra></extra>")
        for m, v in bom_cost.items():
            fig.add_annotation(x=m, y=v, text=f"{v:,.2f}", showarrow=False, yshift=10, font=dict(size=12))
        show(style_fig(fig, 430))
    with c2:
        cnt = parts["n_models"].value_counts().reindex(range(1, N + 1), fill_value=0).reset_index()
        cnt.columns = ["n", "parts"]
        fig = px.bar(cnt, x="n", y="parts", labels={"n": "使用機種數", "parts": "料號數"},
                     title="料號共用程度 (被幾個機種使用)", text="parts")
        fig.update_traces(marker_color=SERIES[0], textposition="outside",
                          hovertemplate="被 %{x} 個機種使用: %{y} 個料號<extra></extra>")
        fig.update_xaxes(dtick=1)
        show(style_fig(fig, 430, legend=False))

    st.subheader("BOM 摘要")
    summ = pd.DataFrame([{
        "機種": b.model, "成品料號": b.bom_pn, "描述": b.bom_desc, "檔案": os.path.basename(b.path),
        "料號數": len({l.pn for l in b.lines}), "表頭總成本": b.header_total,
        "明細合計": sum(l.amt or 0 for l in b.lines),
        "獨有料號數": int(((parts["n_models"] == 1) & (parts["whereused"] == b.model)).sum()),
    } for b in boms])
    summ["核對"] = summ.apply(lambda r: "✅ 一致" if isinstance(r["表頭總成本"], (int, float))
                              and abs(r["表頭總成本"] - r["明細合計"]) < 1e-6 else "⚠️ 不一致", axis=1)
    st.dataframe(summ, hide_index=True, width="stretch",
                 column_config={"表頭總成本": st.column_config.NumberColumn(format="%.4f"),
                                "明細合計": st.column_config.NumberColumn(format="%.4f")})

    st.subheader("類別成本明細 (USD)")
    lvl = st.radio("層級", ["大類", "細類"], horizontal=True, key="pv_lvl")
    pv = lines.pivot_table(index="cat" if lvl == "大類" else ["cat", "category"], columns="model", values="amt", aggfunc="sum", fill_value=0)
    pv = pv.reindex(columns=models).rename_axis(index={"cat": "大類", "category": "細類"})
    pv["合計"] = pv.sum(axis=1)
    st.dataframe(pv.sort_values("合計", ascending=False).style.format("{:,.4f}"), width="stretch")

# ---------------------------------------------------------------- 同料號不同成本
LT_NOTE = ("BOM 原始 LT 為天數, 已除以 7 換算為周。" if lt_div == 7 else "BOM 原始 LT 即為周, 未換算。")


def cost_report_bytes(boms_, merged_, periods_, costs_, master_):
    buf = io.BytesIO()
    cr.write_cost_report(buf, boms_, merged_, list(periods_), costs_, master_, LT_NOTE)
    return buf.getvalue()


with tabs[1]:
    variants = cr.cost_variants(boms, merged, periods, costs, master)
    impacts = cr.model_impact(boms, variants)
    k2 = st.columns(4)
    k2[0].metric("同料號多成本", f"{len(variants)} 個料號")
    k2[1].metric("BOM 間單價不一致", sum(1 for v in variants if "BOM" in v["source"]))
    k2[2].metric("期別間成本不同", sum(1 for v in variants if "期別" in v["source"]) if periods else "未提供")
    k2[3].metric("統一最低價可降 (各機種每台合計)", f"{sum(r['saving'] for r in impacts):,.4f} USD")
    if not variants:
        st.success("沒有同料號不同成本的情況")
    else:
        top = sorted((v for v in variants if v["impact_bom"] > 0), key=lambda v: -v["impact_bom"])[:15]
        g1, g2 = st.columns(2)
        if top:
            with g1:
                yl = [v["pn"] for v in top][::-1]
                fig = go.Figure(go.Bar(
                    x=[v["impact_bom"] for v in top][::-1], y=yl, orientation="h", marker_color=SERIES[1],
                    text=[f"{v['impact_bom']:.4f}" for v in top][::-1], textposition="outside",
                    customdata=[[v["desc"][:50], cr.fmt_prices(v["bom_prices"])] for v in top][::-1],
                    hovertemplate="%{y}<br>%{customdata[0]}<br>%{customdata[1]}<br>影響 %{x:.4f} USD/台<extra></extra>"))
                fig.update_traces(cliponaxis=False)
                fig.update_xaxes(range=[0, top[0]["impact_bom"] * 1.18])
                fig.update_yaxes(type="category")
                fig.update_layout(title="價差影響前 15 大料號 (USD/台, 各機種合計)")
                show(style_fig(fig, 30 * len(top) + 120, legend=False))
            with g2:
                fig = go.Figure()
                for v in top[::-1]:
                    pts = [(m, x) for m, lst in v["bom_prices"].items() for x in lst]
                    ratios = [x / v["b_lo"] for _, x in pts]
                    fig.add_trace(go.Scatter(x=[1, max(ratios)], y=[v["pn"]] * 2, mode="lines",
                                             line=dict(color="#c2c2c2", width=2), hoverinfo="skip", showlegend=False))
                    fig.add_trace(go.Scatter(
                        x=ratios, y=[v["pn"]] * len(pts), mode="markers", showlegend=False,
                        marker=dict(size=10, color=[SERIES[5] if r_ == 1 else SERIES[7] for r_ in ratios],
                                    line=dict(color="white", width=2)),
                        customdata=[[m, x] for m, x in pts],
                        hovertemplate="%{y} · %{customdata[0]}<br>單價 %{customdata[1]:.6g} (最低價的 %{x:.2f} 倍)<extra></extra>"))
                fig.update_xaxes(type="log", title="單價 ÷ 最低單價 (倍, 對數刻度)",
                                 tickvals=[1, 1.5, 2, 3, 5, 10, 20, 50, 100], ticktext=["1", "1.5", "2", "3", "5", "10", "20", "50", "100"])
                fig.update_yaxes(type="category", categoryorder="array", categoryarray=[v["pn"] for v in top][::-1])
                fig.update_layout(title="各 BOM 單價落點 (綠 = 最低價, 紅 = 高於最低價)")
                show(style_fig(fig, 30 * len(top) + 120, legend=False))
        im = pd.DataFrame(impacts)
        fig = px.bar(im, x="model", y="saving", labels={"model": "機種", "saving": "USD/台"},
                     text=[f"{s_:.4f} ({p_:.2f}%)" for s_, p_ in zip(im["saving"], im["pct"].fillna(0))],
                     category_orders={"model": models}, title="各機種若統一採最低價可降成本 (USD/台, 括號 = 佔 BOM %)")
        fig.update_traces(marker_color=SERIES[0], textposition="outside",
                          customdata=im[["n_higher"]].values,
                          hovertemplate="%{x}: %{y:.4f} USD/台<br>%{customdata[0]} 個料號高於最低價<extra></extra>")
        show(style_fig(fig, 340, legend=False))

        st.subheader("同料號不同成本清單 (Mail 格式)")
        f1, f2 = st.columns([2, 1])
        cq = f1.text_input("篩選料號 / 描述", key="cv_q")
        csrc = f2.multiselect("差異來源", ["BOM 間", "期別間"], default=["BOM 間", "期別間"], key="cv_src")
        rows = []
        for v in variants:
            if not any(c_ in v["source"] for c_ in csrc):
                continue
            if cq and cq.strip().upper() not in v["pn"] and cq.strip().upper() not in v["desc"].upper():
                continue
            d = {"P/N": v["pn"], "description": v["desc"], "LT(周)": v["lt"], "MOQ(pcs)": v["moq"]}
            for p_ in periods:
                d[f"Cost {p_}"] = v["period_costs"].get(p_)
            d.update({"Unit Price": v["price"], "QTY": str(cr.fmt_qty(v["qty"], models)),
                      "Vendor code": v["vendor"], "Stock": v["stock"], "Status": v["status"],
                      "Whereused": ",".join(v["models"]), "差異來源": v["source"],
                      "各 BOM 單價": cr.fmt_prices(v["bom_prices"]) if v["b_lo"] else "",
                      "差距 %": v["b_pct"], "價差影響 (USD/台)": v["impact_bom"] if v["b_lo"] else None,
                      "期別波動 %": v["p_pct"]})
            rows.append(d)
        cv = pd.DataFrame(rows)
        for c_ in ["LT(周)", "MOQ(pcs)", "Unit Price", "Stock", "差距 %", "價差影響 (USD/台)", "期別波動 %"] + \
                  [f"Cost {p_}" for p_ in periods]:
            if c_ in cv:
                cv[c_] = pd.to_numeric(cv[c_], errors="coerce")
        table(cv, column_config={"差距 %": st.column_config.NumberColumn(format="%.1f"),
                                 "期別波動 %": st.column_config.NumberColumn(format="%.1f")})

        st.download_button("⬇️ 下載「同料號不同成本」報告 (Excel)",
                           cost_report_bytes(boms, merged, tuple(periods), costs, master),
                           file_name=f"BOM同料號不同成本報告_{pd.Timestamp.now():%Y%m%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
        with st.expander("分析摘要 (可直接複製貼到 email)", expanded=False):
            rcp = st.text_input("收件人 (選填, 例如 Harvey)", key="mail_to")
            st.code(cr.mail_draft(boms, variants, impacts, len(merged), periods, recipient=rcp), language=None)

# ---------------------------------------------------------------- 共用性
with tabs[2]:
    sets = {m: set(lines.loc[lines["model"] == m, "pn"]) for m in models}
    metric = st.radio("熱圖數值", ["共用料號數", "相似度 (Jaccard %)"], horizontal=True)
    z, txt = [], []
    for a in models:
        zr, tr = [], []
        for b in models:
            inter = len(sets[a] & sets[b])
            val = inter if metric == "共用料號數" else round(100 * inter / max(len(sets[a] | sets[b]), 1), 1)
            zr.append(val)
            tr.append(f"{val}")
        z.append(zr)
        txt.append(tr)
    fig = go.Figure(go.Heatmap(z=z, x=models, y=models, colorscale=SEQ_BLUE, text=txt, texttemplate="%{text}",
                               xgap=2, ygap=2, hovertemplate="%{y} × %{x}: %{z}<extra></extra>",
                               colorbar=dict(title=metric[:4])))
    fig.update_yaxes(autorange="reversed")
    show(style_fig(fig, max(320, 40 * N + 120), legend=False).update_layout(title="機種 × 機種 共用料"))

    st.subheader("Where-used 矩陣")
    f1, f2, f3, f4 = st.columns([2, 1, 1, 1])
    cats = f1.multiselect("類別", sorted(parts["category"].unique()), key="wu_cat")
    rng = f2.slider("使用機種數", 1, N, (1, N), key="wu_n") if N > 1 else (1, 1)
    sort_by = f3.selectbox("排序", ["料號", "使用機種數", "類別"], key="wu_sort")
    wu_mode = f4.radio("顯示", ["使用與否", "用量"], horizontal=True, key="wu_mode")
    sub = parts[(parts["n_models"] >= rng[0]) & (parts["n_models"] <= rng[1])]
    if cats:
        sub = sub[sub["category"].isin(cats)]
    sub = sub.sort_values({"料號": "pn", "使用機種數": "n_models", "類別": "category"}[sort_by],
                          ascending=sort_by != "使用機種數")
    st.caption(f"{len(sub)} 個料號；" + ("藍色 = 有使用，空白 = 未使用 (滑鼠移上可看用量)" if wu_mode == "使用與否"
                                        else "顏色深淺 = 用量 (QTY, 對數刻度)，空白 = 未使用"))
    if len(sub):
        show_n = sub.head(400)
        qcols = [f"QTY {m}" for m in models]

        zq = show_n[qcols].astype(float).values
        ylab = [f"{p}  {d[:38]}" for p, d in zip(show_n["pn"], show_n["desc"])]
        if wu_mode == "使用與否":
            zc, cs, cb = np.where(np.isnan(zq), np.nan, 1.0), [[0, SERIES[0]], [1, SERIES[0]]], None
        else:  # 用量差距極大 (0.0001 ~ 數十), 用對數刻度才看得出差別
            zc, cs, cb = np.log10(zq), SEQ_BLUE, dict(title="QTY", tickvals=[-4, -2, 0, 1, 2],
                                                     ticktext=["0.0001", "0.01", "1", "10", "100"])
        fig = go.Figure(go.Heatmap(z=zc, customdata=zq, x=models, y=ylab, colorscale=cs, xgap=2, ygap=1,
                                   showscale=cb is not None, colorbar=cb,
                                   hovertemplate="%{y}<br>%{x}: QTY %{customdata}<extra></extra>"))
        fig.update_yaxes(autorange="reversed", tickfont=dict(size=11))
        show(style_fig(fig, min(18 * len(show_n) + 120, 7000), legend=False))
        if len(sub) > 400:
            st.caption("僅顯示前 400 筆，請用篩選縮小範圍。")

    st.subheader("各機種獨有料")
    uniq = parts[parts["n_models"] == 1]
    ucnt = uniq.groupby("whereused").size().reindex(models, fill_value=0)
    uamt = lines[lines["pn"].isin(uniq["pn"])].groupby("model")["amt"].sum().reindex(models, fill_value=0)
    cc1, cc2 = st.columns(2)
    fig = px.bar(x=models, y=ucnt.values, labels={"x": "機種", "y": "料號數"}, title="獨有料號數", text=ucnt.values)
    fig.update_traces(marker_color=SERIES[0], textposition="outside")
    with cc1:
        show(style_fig(fig, 340, legend=False))
    fig = px.bar(x=models, y=uamt.values, labels={"x": "機種", "y": "USD"}, title="獨有料成本 (USD)",
                 text=[f"{v:,.2f}" for v in uamt.values])
    fig.update_traces(marker_color=SERIES[1], textposition="outside")
    with cc2:
        show(style_fig(fig, 340, legend=False))
    um = st.selectbox("查看機種獨有料", models, key="uniq_m")
    table(uniq[uniq["whereused"] == um][["pn", "desc", "category", "lt", "moq", "price", f"QTY {um}"]])

# ---------------------------------------------------------------- 機種比較
with tabs[3]:
    if N < 2:
        st.info("至少需要兩個機種才能比較")
    else:
        a1, a2 = st.columns(2)
        A = a1.selectbox("機種 A (基準)", models, index=0)
        B = a2.selectbox("機種 B", models, index=1)
        la = lines[lines["model"] == A].set_index("pn")
        lb = lines[lines["model"] == B].set_index("pn")
        allpn = sorted(set(la.index) | set(lb.index), key=bm.natural_key)
        cmp_rows = []
        for pn in allpn:
            ra = la.loc[pn] if pn in la.index else None
            rb = lb.loc[pn] if pn in lb.index else None
            if ra is None:
                kind = f"僅 {B}"
            elif rb is None:
                kind = f"僅 {A}"
            elif abs(ra["qty"] - rb["qty"]) > 1e-9:
                kind = "用量不同"
            elif (ra["price"] or 0) != (rb["price"] or 0):
                kind = "價格不同"
            else:
                kind = "相同"
            base = ra if ra is not None else rb
            amt_a = ra["amt"] if ra is not None else 0.0
            amt_b = rb["amt"] if rb is not None else 0.0
            cmp_rows.append({"差異": kind, "P/N": pn, "Description": base["desc"], "類別": base["category"],
                             f"QTY {A}": ra["qty"] if ra is not None else None,
                             f"QTY {B}": rb["qty"] if rb is not None else None,
                             f"Price {A}": ra["price"] if ra is not None else None,
                             f"Price {B}": rb["price"] if rb is not None else None,
                             f"AMT {A}": amt_a, f"AMT {B}": amt_b, "成本差 (B−A)": amt_b - amt_a})
        cmp = pd.DataFrame(cmp_rows)
        for c_ in cmp.columns[4:]:
            cmp[c_] = pd.to_numeric(cmp[c_], errors="coerce")
        ca, cb = bom_cost[A], bom_cost[B]
        m = st.columns(5)
        m[0].metric(f"{A} 成本", f"{ca:,.3f}")
        m[1].metric(f"{B} 成本", f"{cb:,.3f}", f"{cb - ca:+,.3f}", delta_color="inverse")
        m[2].metric("共用料號", int((~cmp["差異"].str.startswith("僅")).sum()))
        m[3].metric(f"僅 {A}", int((cmp["差異"] == f"僅 {A}").sum()))
        m[4].metric(f"僅 {B}", int((cmp["差異"] == f"僅 {B}").sum()))

        g = cmp.groupby(cmp["類別"].map(bm.group))["成本差 (B−A)"].sum()
        g = g[g.abs() > 1e-9].sort_values()
        if len(g):
            fig = go.Figure(go.Bar(
                x=g.values, y=g.index, orientation="h",
                marker_color=[DIV_UP if v > 0 else DIV_DOWN for v in g.values],
                text=[f"{v:+,.3f}" for v in g.values], textposition="outside",
                hovertemplate="%{y}: %{x:+,.4f} USD<extra></extra>"))
            fig.update_layout(title=f"成本差異來源 (依大類, {B} − {A}；紅=增加、藍=減少)")
            show(style_fig(fig, max(260, 28 * len(g) + 100), legend=False))
        else:
            st.success("兩機種各類別成本相同")

        kinds = [k for k in [f"僅 {A}", f"僅 {B}", "用量不同", "價格不同", "相同"] if k in set(cmp["差異"])]
        pick_k = st.multiselect("顯示差異類型", kinds, default=[k for k in kinds if k != "相同"])
        view = cmp[cmp["差異"].isin(pick_k)].copy()
        view = view.reindex(view["成本差 (B−A)"].abs().sort_values(ascending=False).index)
        table(view)

# ---------------------------------------------------------------- 料號查詢
with tabs[4]:
    q = st.text_input("搜尋料號或描述 (例如 291020000659、MLCC、ANTENNA)")
    cand = parts
    if q:
        ql = q.strip().upper()
        cand = parts[parts["pn"].str.contains(ql, regex=False) | parts["desc"].str.upper().str.contains(ql, regex=False)]
    if cand.empty:
        st.warning("找不到符合的料號")
    else:
        opts = [f"{p} | {d[:70]}" for p, d in zip(cand["pn"], cand["desc"])]
        chosen = st.selectbox(f"符合 {len(cand)} 筆", opts)
        pn = chosen.split(" | ")[0]
        pr = parts[parts["pn"] == pn].iloc[0]
        st.markdown(f"#### {pn}\n{pr['desc']}")
        mm = st.columns(6)
        mm[0].metric("LT (周)", "—" if pd.isna(pr["lt"]) else pr["lt"])
        mm[1].metric("MOQ", "—" if pd.isna(pr["moq"]) else f"{pr['moq']:,.0f}")
        mm[2].metric("Unit Price", "—" if pd.isna(pr["price"]) else f"{pr['price']:.5g}")
        mm[3].metric("使用機種數", f"{pr['n_models']} / {N}")
        mm[4].metric("Status", pr["status"] or "—")
        mm[5].metric("Stock", "—" if pd.isna(pr["stock"]) else f"{pr['stock']:,.0f}")
        st.caption(f"Vendor code: {pr['vendor'] or '—'}　Maker: {pr['maker'] or '—'}　類別: {pr['category']}"
                   + (f"　⚠️ 各 BOM 不一致: {pr['diff_fields']}" if pr["diff_fields"] else ""))
        pl = lines[lines["pn"] == pn][["model", "qty", "price", "amt", "lt", "moq"]]
        p1, p2 = st.columns(2)
        with p1:
            fig = px.bar(pl, x="model", y="amt", text=[f"{v:,.4f}" for v in pl["amt"]],
                         category_orders={"model": models}, labels={"model": "機種", "amt": "USD"},
                         title="各機種此料號金額 (QTY × Price)")
            fig.update_traces(marker_color=SERIES[0], textposition="outside",
                              customdata=pl[["qty", "price"]].values,
                              hovertemplate="%{x}<br>QTY %{customdata[0]} × %{customdata[1]}<br>= %{y:,.5f} USD<extra></extra>")
            show(style_fig(fig, 340, legend=False))
        with p2:
            if periods:
                cv = [(p, costs.get(pn, {}).get(p)) for p in periods]
                cv = [(p, v) for p, v in cv if v is not None]
                if cv:
                    fig = go.Figure()
                    fig.add_trace(go.Scatter(x=[p for p, _ in cv], y=[v for _, v in cv], mode="lines+markers",
                                             name="Cost", line=dict(color=SERIES[0], width=2),
                                             marker=dict(size=9), hovertemplate="%{x}: %{y:.5g}<extra>Cost</extra>"))
                    if not pd.isna(pr["price"]):
                        fig.add_hline(y=pr["price"], line_dash="dot", line_color=SERIES[1],
                                      annotation_text=f"Unit Price {pr['price']:.5g}", annotation_position="top left")
                    fig.update_layout(title="成本趨勢 (USD)")
                    show(style_fig(fig, 340, legend=False))
                else:
                    st.info("成本資料中無此料號")
            else:
                st.info("上傳成本資料後可看成本趨勢")
        table(pl.rename(columns={"model": "機種", "qty": "QTY", "amt": "AMT"}))

# ---------------------------------------------------------------- 交期與風險
with tabs[5]:
    maxlt = float(parts["lt"].max() or 1)
    thr = st.slider("長交期門檻 (周)", 1, int(maxlt) + 1, min(26, int(maxlt)))
    r1, r2 = st.columns(2)
    with r1:
        fig = px.histogram(parts.dropna(subset=["lt"]), x="lt", nbins=30, labels={"lt": "LT (周)"},
                           title="交期分布 (料號數)")
        fig.update_traces(marker_color=SERIES[0], marker_line_width=1, marker_line_color="white",
                          hovertemplate="LT %{x} 周: %{y} 個料號<extra></extra>")
        fig.add_vline(x=thr, line_dash="dot", line_color="#666666",
                      annotation_text=f"門檻 {thr} 周", annotation_position="top right")
        show(style_fig(fig, 360, legend=False).update_yaxes(title="料號數"))
    long_pn = set(parts.loc[parts["lt"] >= thr, "pn"])
    with r2:
        la_ = lines[lines["pn"].isin(long_pn)].groupby("model").agg(n=("pn", "nunique"), amt=("amt", "sum"))
        la_ = la_.reindex(models, fill_value=0)
        la_["share"] = 100 * la_["amt"] / bom_cost
        fig = px.bar(la_.reset_index(), x="model", y="share", labels={"model": "機種", "share": "%"},
                     text=[f"{s:.1f}% ({n})" for s, n in zip(la_["share"], la_["n"])],
                     title=f"長交期料 (≥ {thr} 周) 佔 BOM 成本比例 (括號 = 料號數)")
        fig.update_traces(marker_color=SERIES[1], textposition="outside",
                          hovertemplate="%{x}: %{y:.1f}%<extra></extra>")
        show(style_fig(fig, 360, legend=False))
    table(parts[parts["pn"].isin(long_pn)].sort_values("lt", ascending=False)[
        ["pn", "desc", "category", "lt", "moq", "price", "n_models", "whereused", "status"]])

    st.subheader("物料狀態 (EOL / Uncertain / MP)")
    if not master:
        st.info("上傳物料主檔後可分析 EOL / Uncertain 風險")
    else:
        lt2 = lines.merge(parts[["pn", "status"]], on="pn", how="left")
        lt2["status"] = lt2["status"].fillna("未提供")
        s_order = [s for s in ["EOL", "Uncertain", "MP", "未提供"] if s in set(lt2["status"])] + \
                  sorted(set(lt2["status"]) - set(STATUS_COLOR))
        basis = st.radio("依", ["料號數", "金額"], horizontal=True, key="st_basis")
        g = (lt2.groupby(["model", "status"])["pn"].nunique() if basis == "料號數"
             else lt2.groupby(["model", "status"])["amt"].sum()).rename("v").reset_index()
        fig = px.bar(g, x="model", y="v", color="status", category_orders={"model": models, "status": s_order},
                     color_discrete_map={**STATUS_COLOR, **{s: OTHER_COLOR for s in s_order if s not in STATUS_COLOR}},
                     labels={"model": "機種", "v": basis, "status": "Status"}, title=f"各機種物料狀態 ({basis})")
        fig.update_traces(marker_line_width=1, marker_line_color="white")
        show(style_fig(fig, 380))
        risk = parts[parts["status"].isin(["EOL", "Uncertain"])].sort_values(["status", "n_models"],
                                                                              ascending=[True, False])
        st.markdown(f"**🔴 EOL / 🟡 Uncertain 料號：{len(risk)} 筆**")
        table(risk[["status", "pn", "desc", "stock", "lt", "moq", "vendor", "n_models", "whereused"]])

# ---------------------------------------------------------------- 差異與缺漏
with tabs[6]:
    st.subheader(f"各 BOM 不一致 ({len(diffs)})")
    if diffs:
        drows = []
        for pn, desc, f, per_model, val in diffs:
            d = {"P/N": pn, "Description": desc, "欄位": bm.FIELD_NAME[f], "採用值": f"{val:.6g}" if isinstance(val, float) else str(val)}
            nums = [x for v in per_model.values() for x in v if isinstance(x, (int, float))]
            d["差距 %"] = (100 * (max(nums) - min(nums)) / min(nums)) if nums and min(nums) > 0 else None
            for m_ in models:
                d[m_] = ", ".join(map(str, per_model.get(m_, [])))
            drows.append(d)
        dd = pd.DataFrame(drows)
        dd["差距 %"] = pd.to_numeric(dd["差距 %"], errors="coerce")
        fsel = st.multiselect("欄位", sorted(dd["欄位"].unique()), default=sorted(dd["欄位"].unique()))
        dd = dd[dd["欄位"].isin(fsel)]
        top = dd[dd["欄位"] == "Unit Price"].dropna(subset=["差距 %"]).nlargest(15, "差距 %")
        if len(top):
            fig = px.bar(top.iloc[::-1], x="差距 %", y="P/N", orientation="h",
                         text=[f"{v:.0f}%" for v in top.iloc[::-1]["差距 %"]],
                         hover_data={"Description": True}, title="Unit Price 差距最大的料號 (最高價 / 最低價 − 1)")
            fig.update_traces(marker_color=SERIES[1], textposition="outside")
            fig.update_yaxes(type="category")
            show(style_fig(fig, 28 * len(top) + 120, legend=False))
        table(dd, column_config={"差距 %": st.column_config.NumberColumn(format="%.1f")})
    else:
        st.success("各 BOM 的 LT / MOQ / Unit Price 皆一致")
    st.subheader("資料缺漏")
    miss = parts[parts["missing"] != ""][["pn", "desc", "whereused", "missing"]]
    if len(miss):
        mc = pd.Series([x for s in miss["missing"] for x in s.split("、")]).str.replace(r" \(.*", "", regex=True)
        mc = mc.value_counts()
        fig = px.bar(x=mc.values, y=mc.index, orientation="h", text=mc.values,
                     labels={"x": "料號數", "y": ""}, title="缺漏欄位統計")
        fig.update_traces(marker_color=SERIES[0], textposition="outside")
        show(style_fig(fig, 30 * len(mc) + 110, legend=False).update_yaxes(autorange="reversed"))
        table(miss)
    else:
        st.success("無資料缺漏")

# ---------------------------------------------------------------- 資料表與下載
with tabs[7]:
    t1, t2, t3 = st.columns([2, 2, 1])
    q2 = t1.text_input("篩選 (料號 / 描述)", key="tbl_q")
    c_sel = t2.multiselect("類別", sorted(parts["category"].unique()), key="tbl_cat")
    only_common = t3.checkbox("只看全機種共用")
    tv = parts.copy()
    if q2:
        u = q2.strip().upper()
        tv = tv[tv["pn"].str.contains(u, regex=False) | tv["desc"].str.upper().str.contains(u, regex=False)]
    if c_sel:
        tv = tv[tv["category"].isin(c_sel)]
    if only_common:
        tv = tv[tv["n_models"] == N]
    st.caption(f"{len(tv)} 筆")
    table(tv, height=520)

    st.subheader("下載")
    d1, d0, d2, d3 = st.columns(4)
    buf = io.BytesIO()
    bm.write_report(buf, boms, models, merged, diffs, periods, costs, master, LT_NOTE)
    d1.download_button("⬇️ Excel 整併報表", buf.getvalue(), file_name=f"BOM整併報表_{pd.Timestamp.now():%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", width="stretch")
    d0.download_button("⬇️ 同料號不同成本報告",
                       cost_report_bytes(boms, merged, tuple(periods), costs, master),
                       file_name=f"BOM同料號不同成本報告_{pd.Timestamp.now():%Y%m%d}.xlsx", width="stretch")
    tdir = tempfile.mkdtemp(prefix="bomtpl_")
    tp1, tp2 = bm.write_templates(tdir, merged, period_mode)
    with open(tp1, "rb") as f:
        d2.download_button("⬇️ 成本資料範本", f.read(), file_name=os.path.basename(tp1), width="stretch")
    with open(tp2, "rb") as f:
        d3.download_button("⬇️ 物料主檔範本", f.read(), file_name=os.path.basename(tp2), width="stretch")
