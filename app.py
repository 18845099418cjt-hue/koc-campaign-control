from __future__ import annotations

from io import BytesIO
from pathlib import Path
from datetime import datetime
import json
import os

import numpy as np
import pandas as pd
import streamlit as st

from data_engine import (
    AGENCY_CONFIG_COLUMNS,
    STANDARD_AD_COLUMNS,
    STANDARD_KOC_COLUMNS,
    combine_sources_full,
    make_template_bytes,
    read_workbook_full,
)

try:
    import plotly.express as px
    PLOTLY = True
except Exception:
    PLOTLY = False


st.set_page_config(page_title="KOC Campaign Control", page_icon="◈", layout="wide", initial_sidebar_state="expanded")
st.markdown(
    """
    <style>
    :root { --ink:#152B24; --muted:#6B7C75; --line:#E4ECE7; --green:#2E7D63; --mint:#EAF5EF; }
    .block-container {max-width: 1480px; padding: 1.8rem 2.8rem 3rem 2.8rem;}
    section[data-testid="stSidebar"] {background:#F8FBF9;border-right:1px solid var(--line);}
    section[data-testid="stSidebar"] .block-container {padding: 1.25rem 1rem;}
    h1,h2,h3 {color:var(--ink); letter-spacing:-.02em;}
    h1 {font-size:2rem; margin-bottom:.25rem;} h2 {font-size:1.25rem; margin-top:1.4rem;}
    div[data-testid="stMetric"] {background:white;border:1px solid var(--line);padding:15px 16px;border-radius:14px;box-shadow:0 2px 10px rgba(21,43,36,.04);}
    div[data-testid="stMetricLabel"] {color:var(--muted);font-weight:600;} div[data-testid="stMetricValue"] {color:var(--ink);font-size:1.55rem;}
    .section-card {background:white;border:1px solid var(--line);border-radius:16px;padding:18px 20px;margin:12px 0;box-shadow:0 2px 10px rgba(21,43,36,.03);}
    .eyebrow {font-size:.72rem;letter-spacing:.12em;text-transform:uppercase;color:var(--green);font-weight:800;}
    .subtle {color:var(--muted);font-size:.9rem;}
    .badge {display:inline-block;padding:4px 9px;border-radius:999px;font-weight:700;font-size:.78rem;}
    .badge-ok {background:#E5F4EB;color:#26724E;}.badge-warn {background:#FFF2D0;color:#916B18;}.badge-bad {background:#FCE8E8;color:#A53B3B;}.badge-neutral {background:#EEF2F0;color:#64746D;}
    .stTabs [data-baseweb="tab-list"] {gap:8px;border-bottom:1px solid var(--line);}
    .stTabs [data-baseweb="tab"] {height:46px;padding:0 16px;border-radius:10px 10px 0 0;}
    .stTabs [aria-selected="true"] {color:var(--green);font-weight:800;background:var(--mint);}
    </style>
    """, unsafe_allow_html=True)

BASELINE = Path(os.getenv("KOC_BASELINE_PATH", str(Path(__file__).resolve().parent / "baseline.xlsx")))
PROJECT_DIR = Path(__file__).resolve().parent
HISTORY_DIR = Path(os.getenv("KOC_HISTORY_DIR", str(PROJECT_DIR / "history")))


def fmt(value, digits=0):
    return "—" if value is None or pd.isna(value) else f"{value:,.{digits}f}"


def pct(value, digits=1):
    return "—" if value is None or pd.isna(value) else f"{value * 100:.{digits}f}%"


def safe_ratio(a, b):
    return a / b if b and pd.notna(b) else np.nan


def plot_bar(frame, x, y, title):
    if frame.empty:
        st.info("暂无数据")
        return
    if PLOTLY:
        fig = px.bar(frame, x=x, y=y, barmode="group", title=title, template="simple_white")
        fig.update_layout(margin=dict(l=4, r=4, t=46, b=4), legend_title_text="", paper_bgcolor="white", plot_bgcolor="white")
        st.plotly_chart(fig, use_container_width=True)
    else:
        st.caption(title)
        st.bar_chart(frame.set_index(x)[y])


def plot_line(frame, x, y, title):
    if frame.empty:
        st.info("暂无历史快照")
        return
    if PLOTLY:
        fig = px.line(frame, x=x, y=y, markers=True, title=title, template="simple_white")
        fig.update_layout(margin=dict(l=4, r=4, t=46, b=4), paper_bgcolor="white", plot_bgcolor="white")
        st.plotly_chart(fig, use_container_width=True)
    else:
        st.caption(title)
        st.line_chart(frame.set_index(x)[y])


def normalize_inputs(ad, koc, config):
    ad = ad.copy() if ad is not None else pd.DataFrame(columns=STANDARD_AD_COLUMNS)
    koc = koc.copy() if koc is not None else pd.DataFrame(columns=STANDARD_KOC_COLUMNS)
    config = config.copy() if config is not None else pd.DataFrame(columns=AGENCY_CONFIG_COLUMNS)
    for col in STANDARD_AD_COLUMNS:
        if col not in ad.columns: ad[col] = np.nan
    for col in STANDARD_KOC_COLUMNS:
        if col not in koc.columns: koc[col] = np.nan
    for col in AGENCY_CONFIG_COLUMNS:
        if col not in config.columns: config[col] = np.nan
    koc["KOC_ID"] = koc["KOC_ID"].fillna("").astype(str).str.strip()
    koc["KOC_Name"] = koc["KOC_Name"].fillna("").astype(str).str.strip()
    koc["Post_URL"] = koc["Post_URL"].fillna("").astype(str).str.strip()
    koc["Delivery_Type"] = koc["Delivery_Type"].fillna("").astype(str).replace({"Organic": "自然投稿", "organic": "自然投稿", "Boost IG": "Boost", "boost": "Boost"})
    koc.loc[koc["Delivery_Type"].eq(""), "Delivery_Type"] = "自然投稿"
    for col in ["Cost_HKD", "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement", "KPI_Target"]:
        koc[col] = pd.to_numeric(koc[col], errors="coerce")
    if not koc.empty:
        calculated = koc[["Likes", "Comments", "Shares", "Saves"]].fillna(0).sum(axis=1)
        koc["Engagement"] = koc["Engagement"].fillna(calculated.where(calculated > 0))
    config["Agency"] = config["Agency"].fillna("").astype(str).str.strip()
    for col in AGENCY_CONFIG_COLUMNS[1:-1]:
        config[col] = pd.to_numeric(config[col], errors="coerce")
    return ad, koc, config


def koc_rollup(koc):
    columns = ["Agency", "KOC_Key", "KOC_Name", "Organic_Posts", "Boost_Posts", "Organic_Cost", "Boost_Cost", "Total_Cost", "Organic_Impressions", "Boost_Impressions", "Total_Impressions", "Organic_Engagement", "Boost_Engagement", "Total_Engagement", "CPM", "CPE", "KPI_Target", "KPI_Actual", "KPI_Attainment"]
    if koc.empty: return pd.DataFrame(columns=columns)
    x = koc.copy()
    x["KOC_Key"] = x["KOC_ID"].where(x["KOC_ID"].ne(""), x["KOC_Name"].str.lower().str.replace(r"\s+", "", regex=True))
    x["KOC_Key"] = x["Agency"].astype(str) + "|" + x["KOC_Key"].astype(str)
    organic = x[x["Delivery_Type"].str.contains("自然|Organic", case=False, na=False)]
    boost = x[x["Delivery_Type"].str.contains("Boost", case=False, na=False)]
    def agg(df, prefix):
        if df.empty: return pd.DataFrame(columns=["KOC_Key", f"{prefix}_Posts", f"{prefix}_Cost", f"{prefix}_Impressions", f"{prefix}_Engagement"])
        return df.groupby("KOC_Key", dropna=False).agg(**{f"{prefix}_Posts": ("Post_URL", "nunique"), f"{prefix}_Cost": ("Cost_HKD", "sum"), f"{prefix}_Impressions": ("Impressions", "sum"), f"{prefix}_Engagement": ("Engagement", "sum")}).reset_index()
    out = x[["KOC_Key", "Agency", "KOC_Name"]].drop_duplicates("KOC_Key").merge(agg(organic, "Organic"), on="KOC_Key", how="left").merge(agg(boost, "Boost"), on="KOC_Key", how="left")
    for c in ["Organic_Posts", "Boost_Posts", "Organic_Cost", "Boost_Cost", "Organic_Impressions", "Boost_Impressions", "Organic_Engagement", "Boost_Engagement"]:
        if c not in out.columns: out[c] = 0
        out[c] = out[c].fillna(0)
    out["Total_Cost"] = out["Organic_Cost"] + out["Boost_Cost"]
    out["Total_Impressions"] = out["Organic_Impressions"] + out["Boost_Impressions"]
    out["Total_Engagement"] = out["Organic_Engagement"] + out["Boost_Engagement"]
    out["CPM"] = np.where(out["Total_Impressions"] > 0, out["Total_Cost"] / out["Total_Impressions"] * 1000, np.nan)
    out["CPE"] = np.where(out["Total_Engagement"] > 0, out["Total_Cost"] / out["Total_Engagement"], np.nan)
    target = x.groupby("KOC_Key")["KPI_Target"].max().rename("KPI_Target")
    out = out.merge(target, on="KOC_Key", how="left")
    out["KPI_Actual"] = out["Total_Impressions"]
    out["KPI_Attainment"] = np.where(out["KPI_Target"] > 0, out["KPI_Actual"] / out["KPI_Target"], np.nan)
    return out


def agency_kpi_rollup(koc, config):
    agencies = list(dict.fromkeys(list(config["Agency"].dropna()) + list(koc["Agency"].dropna())))
    rows = []
    for agency in agencies:
        cfg = config[config["Agency"].eq(agency)].iloc[0] if (not config.empty and config["Agency"].eq(agency).any()) else pd.Series(dtype=object)
        data = koc[koc["Agency"].eq(agency)]
        organic = data[data["Delivery_Type"].str.contains("自然|Organic", case=False, na=False)]
        boost = data[data["Delivery_Type"].str.contains("Boost", case=False, na=False)]
        def total(df, col): return float(df[col].sum()) if not df.empty else 0.0
        oi, oe, oc = total(organic, "Impressions"), total(organic, "Engagement"), total(organic, "Cost_HKD")
        bi, be, bc = total(boost, "Impressions"), total(boost, "Engagement"), total(boost, "Cost_HKD")
        row = {"Agency": agency, "KOC人数": cfg.get("Headcount", np.nan), "投稿数": int(data["Post_URL"].replace("", np.nan).nunique()) if not data.empty else 0,
               "Organic_费用": oc, "Organic_曝光": oi, "Organic_互动": oe, "Organic_CPE": safe_ratio(oc, oe),
               "Boost_费用": bc, "Boost_曝光": bi, "Boost_互动": be, "Boost_CPM": safe_ratio(bc * 1000, bi),
               "总费用": oc + bc, "总曝光": oi + bi, "总互动": oe + be}
        targets = {"Organic_曝光": cfg.get("Organic_Impressions_Target", np.nan), "Organic_互动": cfg.get("Organic_Engagement_Target", np.nan), "Organic_CPE": cfg.get("Organic_CPE_Target", np.nan),
                   "Boost_曝光": cfg.get("Boost_Impressions_Target", np.nan), "Boost_互动": cfg.get("Boost_Engagement_Target", np.nan), "Boost_CPM": cfg.get("Boost_CPM_Target", np.nan),
                   "总曝光": cfg.get("Total_Impressions_Target", np.nan), "总互动": cfg.get("Total_Engagement_Target", np.nan)}
        scores = []
        for metric, target in targets.items():
            actual = row[metric]
            if pd.isna(target) or target <= 0 or pd.isna(actual): continue
            score = target / actual if metric.endswith("CPE") or metric.endswith("CPM") else actual / target
            row[f"{metric}_目标"] = target
            row[f"{metric}_达成率"] = score
            scores.append(score)
        threshold = cfg.get("KPI_Threshold", 0.8) if not cfg.empty else 0.8
        row["KPI达成率"] = float(np.mean(scores)) if scores else np.nan
        row["KPI状态"] = "达标" if scores and row["KPI达成率"] >= threshold else ("待配置" if not scores else "未达标")
        row["KPI阈值"] = threshold
        rows.append(row)
    return pd.DataFrame(rows)


def quality_checks(ad, koc, config):
    rows = []
    def add(level, obj, issue, action): rows.append({"级别": level, "对象": obj, "异常": issue, "处理建议": action, "确认状态": "待确认"})
    if len(config[config["Agency"].ne("")]) < 3:
        add("检查", "机构配置", "尚未配置完整的3家机构名称、人数或KPI目标", "补充 Agency_Config 后再进行正式排名")
    if not koc.empty:
        if koc["KOC_Name"].eq("").any(): add("警告", "KOC名称", f"{int(koc['KOC_Name'].eq('').sum())}行缺少KOC名称", "补充KOC名称或KOC_ID")
        dup = koc["Post_URL"].ne("") & koc["Post_URL"].duplicated(keep=False)
        if dup.any(): add("警告", "投稿链接", f"{int(dup.sum())}行投稿链接重复", "确认是否同一投稿的多次更新")
        if koc["Delivery_Type"].str.contains("Boost", na=False).any() and koc["Boost_Basis"].eq("").any(): add("警告", "Boost口径", "Boost记录存在累计/增量口径缺失", "向机构确认后再并入正式汇总")
        for col in ["Cost_HKD", "Impressions", "Engagement"]:
            if (koc[col] < 0).fillna(False).any(): add("严重", col, "存在负数", "暂停该记录的汇总并核对原始文件")
    if not ad.empty and ad["Cost_Incl_AC_HKD"].isna().any(): add("警告", "费用", f"{int(ad['Cost_Incl_AC_HKD'].isna().sum())}行费用为空", "补充费用或标记不适用")
    if not rows: add("通过", "数据检查", "基础检查未发现异常", "保留人工确认记录")
    return pd.DataFrame(rows)


def summarize_ad(ad, group_cols):
    if ad.empty: return pd.DataFrame()
    out = ad.groupby(group_cols, dropna=False).agg(费用=("Cost_Incl_AC_HKD", "sum"), 曝光=("Impressions", "sum"), 点击=("Clicks", "sum"), 互动=("Engagement", "sum"), 项目数=("Line_Item", "count")).reset_index()
    out["CPM"] = np.where(out["曝光"] > 0, out["费用"] / out["曝光"] * 1000, np.nan)
    out["CPC"] = np.where(out["点击"] > 0, out["费用"] / out["点击"], np.nan)
    out["CTR"] = np.where(out["曝光"] > 0, out["点击"] / out["曝光"], np.nan)
    out["CPE"] = np.where(out["互动"] > 0, out["费用"] / out["互动"], np.nan)
    return out


def save_snapshot(ad, koc, agency_kpi, period):
    HISTORY_DIR.mkdir(parents=True, exist_ok=True)
    folder = HISTORY_DIR / f"{period}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    folder.mkdir(parents=True, exist_ok=True)
    ad.to_csv(folder / "ad_master.csv", index=False, encoding="utf-8-sig")
    koc.to_csv(folder / "koc_master.csv", index=False, encoding="utf-8-sig")
    agency_kpi.to_csv(folder / "agency_kpi.csv", index=False, encoding="utf-8-sig")
    (folder / "meta.json").write_text(json.dumps({"period": period, "saved_at": datetime.now().isoformat()}, ensure_ascii=False, indent=2))
    return folder


def history_frame():
    rows = []
    if not HISTORY_DIR.exists(): return pd.DataFrame()
    for meta in HISTORY_DIR.glob("*/meta.json"):
        try:
            obj = json.loads(meta.read_text())
            kpi = pd.read_csv(meta.parent / "agency_kpi.csv")
            rows.append({"周期": obj.get("period", meta.parent.name), "保存时间": obj.get("saved_at", ""), "费用": kpi.get("总费用", pd.Series(dtype=float)).sum(), "曝光": kpi.get("总曝光", pd.Series(dtype=float)).sum(), "互动": kpi.get("总互动", pd.Series(dtype=float)).sum(), "路径": str(meta.parent)})
        except Exception:
            continue
    return pd.DataFrame(rows)


# ----------------------------- data source -----------------------------
st.title("KOC Campaign Control")
st.caption("三家机构统一数据底表 · Organic / Boost 分析 · KPI 达成率 · 每周报告")

with st.sidebar:
    st.markdown("<div class='eyebrow'>KOC CAMPAIGN CONTROL</div>", unsafe_allow_html=True)
    page = st.radio("导航", ["总览", "机构对比", "KOC排名", "Organic vs Boost", "数据检查", "历史比较", "模板与导出"], label_visibility="collapsed")
    st.divider()
    source_options = ["当前工作簿基线", "上传三家机构文件"] if BASELINE.exists() else ["上传三家机构文件"]
    source_mode = st.radio("数据源", source_options, index=0)
    period = st.text_input("统计周期", value=datetime.now().strftime("%Y-%m-%d"))
    st.caption("建议每周用 YYYY-Wxx 或 YYYY-MM-DD 保存一次快照。")

if source_mode == "上传三家机构文件":
    uploads = st.file_uploader("上传三家机构 Excel", type=["xlsx", "xls"], accept_multiple_files=True)
    if not uploads:
        st.info("请上传机构文件，或切换到当前工作簿基线查看结构预览。")
        st.stop()
    if len(uploads) != 3:
        st.warning(f"当前上传 {len(uploads)} 个文件。正式比较建议固定为3家机构。")
    sources = []
    for i, file in enumerate(uploads):
        default = Path(file.name).stem
        agency_name = st.text_input(f"文件 {i + 1} 机构名称", value=default, key=f"agency_{i}")
        sources.append((file, agency_name))
    ad, koc, config, checks = combine_sources_full(sources)
else:
    ad, legacy_koc, config, checks = read_workbook_full(BASELINE, "内部基线")
    # The current reference workbook contains partial KOC tabs, not the three-agency input set.
    koc = legacy_koc.iloc[0:0].copy()
    config = pd.DataFrame([
        ["机构A", np.nan, np.nan] + [np.nan] * 8 + ["待上传三家机构KPI目标"],
        ["机构B", np.nan, np.nan] + [np.nan] * 8 + ["待上传三家机构KPI目标"],
        ["机构C", np.nan, np.nan] + [np.nan] * 8 + ["待上传三家机构KPI目标"],
    ], columns=AGENCY_CONFIG_COLUMNS)

ad, koc, config = normalize_inputs(ad, koc, config)

# Allow the user to correct agency names, headcount and targets without editing code.
if page in {"机构对比", "模板与导出"}:
    with st.expander("机构配置：名称、人数及各自 KPI 目标", expanded=(source_mode == "当前工作簿基线")):
        config = st.data_editor(config, num_rows="dynamic", use_container_width=True, hide_index=True, key="agency_config_editor")
        config = normalize_inputs(ad, koc, config)[2]

koc_detail = koc.copy()
koc_summary = koc_rollup(koc_detail)
agency_kpi = agency_kpi_rollup(koc_detail, config)
ad_agency = summarize_ad(ad, ["Agency"]) if not ad.empty else pd.DataFrame()
ad_campaign = summarize_ad(ad, ["Campaign", "Channel", "Delivery_Type"]) if not ad.empty else pd.DataFrame()
checks_auto = quality_checks(ad, koc_detail, config)
overall = agency_kpi["KPI达成率"].mean() if not agency_kpi.empty else np.nan
total_cost = koc_detail["Cost_HKD"].sum() if not koc_detail.empty else (ad["Cost_Incl_AC_HKD"].sum() if not ad.empty else np.nan)
total_imp = koc_detail["Impressions"].sum() if not koc_detail.empty else (ad["Impressions"].sum() if not ad.empty else np.nan)
total_eng = koc_detail["Engagement"].sum() if not koc_detail.empty else (ad["Engagement"].sum() if not ad.empty else np.nan)
total_cpm = safe_ratio(total_cost * 1000, total_imp)
total_cpe = safe_ratio(total_cost, total_eng)

if source_mode == "当前工作簿基线":
    st.warning("当前为内部工作簿基线预览。正式机构对比需要上传三家机构的 KOC / 广告原始文件，并补充每家机构自己的 KPI 目标。")

if page == "总览":
    st.markdown("<div class='eyebrow'>EXECUTIVE OVERVIEW</div>", unsafe_allow_html=True)
    st.header("Q4 KOC效果总览")
    st.caption("费用、曝光、互动和 KPI 达成率来自同一周期的三家机构底表。会员投稿链接只保留在明细层。")
    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("合作机构", fmt(config["Agency"].replace("", np.nan).nunique()))
    c2.metric("KOC人数", fmt(koc_summary["KOC_Key"].nunique() if not koc_summary.empty else 0))
    c3.metric("总费用", f"HK$ {fmt(total_cost)}")
    c4.metric("总曝光", fmt(total_imp))
    c5.metric("整体CPM", fmt(total_cpm, 2))
    c6.metric("整体KPI达成", pct(overall))
    left, right = st.columns([1.45, 1])
    with left:
        if not agency_kpi.empty:
            display = agency_kpi[["Agency", "KOC人数", "总费用", "总曝光", "总互动", "KPI达成率", "KPI状态"]].copy()
            st.markdown("<div class='section-card'><div class='eyebrow'>AGENCY SCORECARD</div><h3>三家机构 KPI Scorecard</h3>", unsafe_allow_html=True)
            st.dataframe(display.style.format({"总费用": "HK$ {:,.0f}", "总曝光": "{:,.0f}", "总互动": "{:,.0f}", "KPI达成率": "{:.1%}"}), use_container_width=True, hide_index=True)
            st.markdown("</div>", unsafe_allow_html=True)
    with right:
        if not koc_detail.empty:
            mix = koc_detail.groupby("Delivery_Type", dropna=False).agg(曝光=("Impressions", "sum"), 互动=("Engagement", "sum")).reset_index()
            plot_bar(mix, "Delivery_Type", ["曝光", "互动"], "Organic 与 Boost 贡献")
        elif not ad_campaign.empty:
            plot_bar(ad_campaign.head(8), "Campaign", ["曝光", "互动"], "活动表现")
    if not ad_agency.empty:
        st.markdown("<div class='section-card'><div class='eyebrow'>AD BASELINE</div><h3>广告项目基线</h3>", unsafe_allow_html=True)
        st.dataframe(ad_agency.round(3), use_container_width=True, hide_index=True)
        st.markdown("</div>", unsafe_allow_html=True)

elif page == "机构对比":
    st.markdown("<div class='eyebrow'>AGENCY COMPARISON</div>", unsafe_allow_html=True)
    st.header("机构效果对比")
    st.caption("每家机构使用自己的 KOC 人数和 KPI 目标。人数不同不会直接改变达成率，但会用于人均效率比较。")
    if agency_kpi.empty:
        st.info("暂无机构 KOC 数据。请上传三家机构文件，并在 Agency_Config 中填写目标。")
    else:
        st.dataframe(agency_kpi.round(4), use_container_width=True, hide_index=True)
        chart = agency_kpi[["Agency", "KPI达成率"]].dropna()
        if not chart.empty:
            plot_bar(chart, "Agency", ["KPI达成率"], "机构整体 KPI 达成率")
        cols = st.columns(3)
        for i, (_, row) in enumerate(agency_kpi.iterrows()):
            with cols[i % 3]:
                status = row.get("KPI状态", "待配置")
                color = "badge-ok" if status == "达标" else ("badge-bad" if status == "未达标" else "badge-neutral")
                st.markdown(f"<div class='section-card'><div class='eyebrow'>{row['Agency']}</div><h3>{status}</h3><p class='subtle'>KOC人数：{fmt(row.get('KOC人数'))}　投稿：{fmt(row.get('投稿数'))}</p><p><b>总曝光</b>　{fmt(row.get('总曝光'))}<br><b>总互动</b>　{fmt(row.get('总互动'))}<br><b>总费用</b>　HK$ {fmt(row.get('总费用'))}<br><b>KPI达成率</b>　{pct(row.get('KPI达成率'))}</p></div>", unsafe_allow_html=True)
        detail_cols = [c for c in agency_kpi.columns if c.endswith("达成率") and c != "KPI达成率"]
        if detail_cols:
            detail = agency_kpi[["Agency"] + detail_cols].melt("Agency", var_name="KPI", value_name="达成率").dropna()
            plot_bar(detail, "Agency", ["达成率"], "各机构分项 KPI 达成率")

elif page == "KOC排名":
    st.markdown("<div class='eyebrow'>KOC PERFORMANCE</div>", unsafe_allow_html=True)
    st.header("KOC个人表现排名")
    if koc_summary.empty:
        st.info("当前工作簿没有完整的逐条 KOC 数据。上传后可按曝光、互动、CPM、CPE和KPI达成率排序。")
    else:
        metric = st.selectbox("排名指标", ["Total_Impressions", "Total_Engagement", "CPM", "CPE", "KPI_Attainment"], format_func=lambda x: {"Total_Impressions":"总曝光", "Total_Engagement":"总互动", "CPM":"CPM（低优先）", "CPE":"CPE（低优先）", "KPI_Attainment":"KPI达成率"}[x])
        ascending = metric in {"CPM", "CPE"}
        rank = koc_summary.sort_values(metric, ascending=ascending).head(20)
        st.dataframe(rank.round(4), use_container_width=True, hide_index=True)
        plot_bar(rank.head(10), "KOC_Name", [metric], "TOP 10 KOC")

elif page == "Organic vs Boost":
    st.markdown("<div class='eyebrow'>ORGANIC / BOOST</div>", unsafe_allow_html=True)
    st.header("自然投稿与 Boost 分析")
    st.caption("Boost 数据必须填写累计或增量口径。口径不明的记录会进入异常清单，不直接并入正式结论。")
    if koc_detail.empty:
        st.info("暂无 KOC 明细。")
    else:
        mix = koc_detail.groupby(["Agency", "Delivery_Type"], dropna=False).agg(投稿数=("Post_URL", "nunique"), 费用=("Cost_HKD", "sum"), 曝光=("Impressions", "sum"), 互动=("Engagement", "sum")).reset_index()
        mix["CPM"] = np.where(mix["曝光"] > 0, mix["费用"] / mix["曝光"] * 1000, np.nan)
        mix["CPE"] = np.where(mix["互动"] > 0, mix["费用"] / mix["互动"], np.nan)
        st.dataframe(mix.round(4), use_container_width=True, hide_index=True)
        plot_bar(mix, "Agency", ["曝光", "互动"], "各机构 Organic / Boost 贡献")
        st.subheader("Boost明细")
        st.dataframe(koc_detail[koc_detail["Delivery_Type"].str.contains("Boost", na=False)].drop(columns=["Member_Post_URL"], errors="ignore").round(4), use_container_width=True, hide_index=True)

elif page == "数据检查":
    st.markdown("<div class='eyebrow'>DATA QUALITY</div>", unsafe_allow_html=True)
    st.header("数据质量检查")
    st.caption("程序标记问题，原始数据保留，人工确认后再进入正式报告。")
    st.dataframe(checks_auto, use_container_width=True, hide_index=True)
    if not checks.empty:
        with st.expander("导入识别日志"):
            st.dataframe(checks, use_container_width=True, hide_index=True)
    with st.expander("原始明细预览"):
        st.dataframe(koc_detail, use_container_width=True, hide_index=True)

elif page == "历史比较":
    st.markdown("<div class='eyebrow'>HISTORY</div>", unsafe_allow_html=True)
    st.header("历史周期比较")
    hist = history_frame()
    if hist.empty:
        st.info("尚未保存历史快照。完成一次导入后，在“模板与导出”点击保存快照。")
    else:
        st.dataframe(hist, use_container_width=True, hide_index=True)
        plot_line(hist.sort_values("保存时间"), "周期", "曝光", "历史曝光趋势")

elif page == "模板与导出":
    st.markdown("<div class='eyebrow'>TEMPLATE / EXPORT</div>", unsafe_allow_html=True)
    st.header("模板与报告输出")
    st.write("模板包含三家机构配置、广告项目、KOC明细、KPI规则、字段字典和使用说明。会员投稿链接只保留在明细层。")
    st.download_button("下载三家机构标准模板", data=make_template_bytes(), file_name="三家机构KOC广告效果模板.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    report = BytesIO()
    with pd.ExcelWriter(report, engine="openpyxl") as writer:
        koc_summary.to_excel(writer, sheet_name="KOC_Summary", index=False)
        agency_kpi.to_excel(writer, sheet_name="Agency_Summary", index=False)
        if not ad.empty: ad.to_excel(writer, sheet_name="Ad_Master", index=False)
        koc_detail.drop(columns=["Member_Post_URL"], errors="ignore").to_excel(writer, sheet_name="KOC_Summary_No_Links", index=False)
        koc_detail.to_excel(writer, sheet_name="KOC_Detail", index=False)
        checks_auto.to_excel(writer, sheet_name="Anomaly_Check", index=False)
    st.download_button("下载自动化效果报告", data=report.getvalue(), file_name=f"Q4_KOC效果报告_{period}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if st.button("保存本周期历史快照", type="secondary"):
        folder = save_snapshot(ad, koc_detail, agency_kpi, period)
        st.success(f"已保存：{folder}")
