from __future__ import annotations

from io import BytesIO
from pathlib import Path
from datetime import datetime
import json
import hashlib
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


@st.cache_data(show_spinner=False)
def cached_template_bytes():
    """Keep the empty template out of the rerun path."""
    return make_template_bytes()


@st.cache_data(show_spinner=False)
def cached_full_workbook(payload: bytes, agency: str):
    """Parse an uploaded workbook once per file content and agency name."""
    return read_workbook_full(BytesIO(payload), agency)


@st.cache_data(show_spinner=False)
def cached_sources(payloads: tuple[tuple[bytes, str], ...]):
    """Parse the three agency workbooks once, then reuse the normalized tables."""
    frames = [cached_full_workbook(payload, agency) for payload, agency in payloads]
    ads = [x[0] for x in frames if not x[0].empty]
    kocs = [x[1] for x in frames if not x[1].empty]
    configs = [x[2] for x in frames if not x[2].empty]
    audits = [x[3] for x in frames if not x[3].empty]
    return (
        pd.concat(ads, ignore_index=True) if ads else pd.DataFrame(columns=STANDARD_AD_COLUMNS),
        pd.concat(kocs, ignore_index=True) if kocs else pd.DataFrame(columns=STANDARD_KOC_COLUMNS),
        pd.concat(configs, ignore_index=True) if configs else pd.DataFrame(columns=AGENCY_CONFIG_COLUMNS),
        pd.concat(audits, ignore_index=True) if audits else pd.DataFrame(),
    )


@st.cache_data(show_spinner=False)
def cached_report_bytes(koc_summary, agency_kpi, ad, koc_detail, checks_auto):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        koc_summary.to_excel(writer, sheet_name="KOC_Summary", index=False)
        agency_kpi.to_excel(writer, sheet_name="Agency_Summary", index=False)
        if not ad.empty:
            ad.to_excel(writer, sheet_name="Ad_Master", index=False)
        koc_detail.drop(columns=["Member_Post_URL"], errors="ignore").to_excel(writer, sheet_name="KOC_Summary_No_Links", index=False)
        koc_detail.to_excel(writer, sheet_name="KOC_Detail", index=False)
        checks_auto.to_excel(writer, sheet_name="Anomaly_Check", index=False)
    return out.getvalue()


# ----------------------------- single-page dashboard -----------------------------
st.title("KOC Campaign Control")
st.caption("三家机构统一数据底表 · Organic / Boost 分析 · KPI 达成率 · 每周报告")

with st.sidebar:
    st.markdown("<div class='eyebrow'>KOC CAMPAIGN CONTROL</div>", unsafe_allow_html=True)
    source_options = ["当前工作簿基线", "上传三家机构文件"] if BASELINE.exists() else ["上传三家机构文件"]
    source_mode = st.radio("数据源", source_options, index=0)
    period = st.text_input("统计周期", value=datetime.now().strftime("%Y-%m-%d"))
    st.caption("上传后页面会自动刷新。建议每周用 YYYY-Wxx 或 YYYY-MM-DD 保存快照。")
    if source_mode == "上传三家机构文件":
        uploads = st.file_uploader("上传三家机构 Excel", type=["xlsx", "xls"], accept_multiple_files=True)
        if uploads:
            for i, file in enumerate(uploads):
                st.text_input(f"文件 {i + 1} 机构名称", value=Path(file.name).stem, key=f"agency_{i}")

if source_mode == "上传三家机构文件":
    uploads = uploads if "uploads" in locals() else []
    if not uploads:
        st.info("还没有上传文件。你可以直接在下方空白表格中粘贴或输入三家机构数据，也可以先上传 Excel。")
        ad = pd.DataFrame(columns=STANDARD_AD_COLUMNS)
        koc = pd.DataFrame(columns=STANDARD_KOC_COLUMNS)
        config = pd.DataFrame([
            ["机构A", np.nan, 0.8] + [np.nan] * 8 + ["可直接编辑机构名称、人数和 KPI 目标"],
            ["机构B", np.nan, 0.8] + [np.nan] * 8 + ["可直接编辑机构名称、人数和 KPI 目标"],
            ["机构C", np.nan, 0.8] + [np.nan] * 8 + ["可直接编辑机构名称、人数和 KPI 目标"],
        ], columns=AGENCY_CONFIG_COLUMNS)
        checks = pd.DataFrame()
        data_signature = "empty-upload"
    else:
        if len(uploads) != 3:
            st.warning(f"当前上传 {len(uploads)} 个文件。正式比较建议固定为 3 家机构。")
        payloads = tuple((file.getvalue(), st.session_state.get(f"agency_{i}", Path(file.name).stem)) for i, file in enumerate(uploads))
        ad, koc, config, checks = cached_sources(payloads)
        data_signature = hashlib.sha1("|".join(f"{agency}:{hashlib.sha1(payload).hexdigest()}" for payload, agency in payloads).encode()).hexdigest()[:10]
else:
    baseline_payload = BASELINE.read_bytes()
    ad, legacy_koc, config, checks = cached_full_workbook(baseline_payload, "内部基线")
    data_signature = hashlib.sha1(baseline_payload).hexdigest()[:10]
    # The reference workbook has partial KOC tabs, not the final three-agency input set.
    koc = legacy_koc.iloc[0:0].copy()
    config = pd.DataFrame([
        ["机构A", np.nan, np.nan] + [np.nan] * 8 + ["待上传三家机构KPI目标"],
        ["机构B", np.nan, np.nan] + [np.nan] * 8 + ["待上传三家机构KPI目标"],
        ["机构C", np.nan, np.nan] + [np.nan] * 8 + ["待上传三家机构KPI目标"],
    ], columns=AGENCY_CONFIG_COLUMNS)

ad, koc, config = normalize_inputs(ad, koc, config)

st.markdown("<div class='eyebrow'>EXECUTIVE OVERVIEW</div>", unsafe_allow_html=True)
st.header("Q4 KOC效果总览")
st.caption("单页滚动式看板：先看总览，再看机构、Organic / Boost、KOC排名、数据检查和导出。会员投稿链接只保留在明细层。")

with st.expander("数据输入与机构 KPI 配置", expanded=(source_mode == "当前工作簿基线")):
    st.caption("机构人数不同可以直接填写；每家机构的 KPI 目标独立计算。")
    config = st.data_editor(config, num_rows="dynamic", use_container_width=True, hide_index=True, key="agency_config_editor")
    config = normalize_inputs(ad, koc, config)[2]

with st.expander("直接编辑三家机构明细（修改后自动重算）", expanded=True):
    st.caption("双击单元格即可修改；也可以从 Excel 复制多行粘贴。修改费用、曝光、互动、投稿链接、自然 / Boost、KPI目标后，下方所有指标会立即更新。Source字段用于追溯，已锁定不可编辑。")
    if st.button("恢复本次导入的原始数据", key=f"reset_detail_{data_signature}"):
        for key in (f"koc_detail_editor_{data_signature}", f"ad_detail_editor_{data_signature}"):
            st.session_state.pop(key, None)
        st.rerun()
    st.subheader("KOC全量明细（含三家机构）")
    koc_editor_disabled = [c for c in ["Source_File", "Source_Sheet", "Source_Row"] if c in koc.columns]
    koc_detail = st.data_editor(
        koc.copy(),
        num_rows="dynamic",
        height=420,
        use_container_width=True,
        hide_index=True,
        disabled=koc_editor_disabled,
        key=f"koc_detail_editor_{data_signature}",
    )
    st.subheader("广告项目全量明细（含三家机构）")
    ad_editor_disabled = [c for c in ["Source_File", "Source_Sheet", "Source_Row"] if c in ad.columns]
    ad_detail = st.data_editor(
        ad.copy(),
        num_rows="dynamic",
        height=360,
        use_container_width=True,
        hide_index=True,
        disabled=ad_editor_disabled,
        key=f"ad_detail_editor_{data_signature}",
    )

ad, koc, config = normalize_inputs(ad_detail, koc_detail, config)
koc_detail = koc.copy()
koc_fee_count = int(koc_detail["Cost_HKD"].notna().sum()) if "Cost_HKD" in koc_detail else 0
if not koc_detail.empty:
    st.caption(f"费用识别：{koc_fee_count:,} / {len(koc_detail):,} 条 KOC 明细已读取费用。Organic 未提供投放类型时已自动归类为自然投稿。")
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

c1, c2, c3, c4, c5, c6 = st.columns(6)
c1.metric("合作机构", fmt(config["Agency"].replace("", np.nan).nunique()))
c2.metric("KOC人数", fmt(koc_summary["KOC_Key"].nunique() if not koc_summary.empty else 0))
c3.metric("总费用", f"HK$ {fmt(total_cost)}")
c4.metric("总曝光", fmt(total_imp))
c5.metric("整体CPM", fmt(total_cpm, 2))
c6.metric("整体KPI达成", pct(overall))

st.divider()
st.markdown("<div class='eyebrow'>AGENCY COMPARISON</div>", unsafe_allow_html=True)
st.header("三家机构效果对比")
if agency_kpi.empty:
    st.info("暂无机构 KOC 数据。上传三家机构文件后会自动显示比较结果。")
else:
    display = agency_kpi[["Agency", "KOC人数", "投稿数", "总费用", "总曝光", "总互动", "KPI达成率", "KPI状态"]].copy()
    st.dataframe(display.style.format({"总费用": "HK$ {:,.0f}", "总曝光": "{:,.0f}", "总互动": "{:,.0f}", "KPI达成率": "{:.1%}"}), use_container_width=True, hide_index=True)
    chart = agency_kpi[["Agency", "KPI达成率"]].dropna()
    if not chart.empty:
        plot_bar(chart, "Agency", ["KPI达成率"], "机构整体 KPI 达成率")

st.divider()
st.markdown("<div class='eyebrow'>ORGANIC / BOOST</div>", unsafe_allow_html=True)
st.header("自然投稿与 Boost 分析")
if koc_detail.empty:
    st.info("暂无 KOC 明细。上传后会显示 Organic / Boost 贡献、成本和明细。")
else:
    mix = koc_detail.groupby(["Agency", "Delivery_Type"], dropna=False).agg(投稿数=("Post_URL", "nunique"), 费用=("Cost_HKD", "sum"), 曝光=("Impressions", "sum"), 互动=("Engagement", "sum")).reset_index()
    mix["CPM"] = np.where(mix["曝光"] > 0, mix["费用"] / mix["曝光"] * 1000, np.nan)
    mix["CPE"] = np.where(mix["互动"] > 0, mix["费用"] / mix["互动"], np.nan)
    st.dataframe(mix.round(4), use_container_width=True, hide_index=True)
    plot_bar(mix, "Agency", ["曝光", "互动"], "各机构 Organic / Boost 贡献")
    with st.expander("查看 Boost 明细"):
        st.dataframe(koc_detail[koc_detail["Delivery_Type"].str.contains("Boost", na=False)].drop(columns=["Member_Post_URL"], errors="ignore").round(4), use_container_width=True, hide_index=True)

st.divider()
st.markdown("<div class='eyebrow'>KOC PERFORMANCE</div>", unsafe_allow_html=True)
st.header("KOC个人表现排名")
if koc_summary.empty:
    st.info("当前没有完整的逐条 KOC 数据。上传后可按曝光、互动、CPM、CPE和 KPI 达成率排序。")
else:
    metric = st.selectbox("排名指标", ["Total_Impressions", "Total_Engagement", "CPM", "CPE", "KPI_Attainment"], format_func=lambda x: {"Total_Impressions":"总曝光", "Total_Engagement":"总互动", "CPM":"CPM（低优先）", "CPE":"CPE（低优先）", "KPI_Attainment":"KPI达成率"}[x])
    rank = koc_summary.sort_values(metric, ascending=metric in {"CPM", "CPE"}).head(20)
    st.dataframe(rank.round(4), use_container_width=True, hide_index=True)
    plot_bar(rank.head(10), "KOC_Name", [metric], "TOP 10 KOC")

st.divider()
with st.expander("数据质量检查", expanded=False):
    st.caption("程序标记问题，原始数据保留，人工确认后再进入正式报告。")
    st.dataframe(checks_auto, use_container_width=True, hide_index=True)
    if not checks.empty:
        with st.expander("导入识别日志"):
            st.dataframe(checks, use_container_width=True, hide_index=True)
    with st.expander("原始明细预览"):
        st.dataframe(koc_detail, use_container_width=True, hide_index=True)

with st.expander("历史周期比较", expanded=False):
    hist = history_frame()
    if hist.empty:
        st.info("尚未保存历史快照。请在下方模板与导出区保存一次快照。")
    else:
        st.dataframe(hist, use_container_width=True, hide_index=True)
        plot_line(hist.sort_values("保存时间"), "周期", "曝光", "历史曝光趋势")

with st.expander("模板与报告导出", expanded=False):
    st.write("模板包含三家机构配置、广告项目、KOC明细、KPI规则、字段字典和使用说明。")
    st.download_button("下载三家机构标准模板", data=cached_template_bytes(), file_name="三家机构KOC广告效果模板.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    report_bytes = cached_report_bytes(koc_summary, agency_kpi, ad, koc_detail, checks_auto)
    st.download_button("下载自动化效果报告", data=report_bytes, file_name=f"Q4_KOC效果报告_{period}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if st.button("保存本周期历史快照", type="secondary"):
        folder = save_snapshot(ad, koc_detail, agency_kpi, period)
        st.success(f"已保存：{folder}")
