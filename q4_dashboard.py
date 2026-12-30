"""Single-page Q4 three-agency dashboard."""

from __future__ import annotations

import hashlib
from io import BytesIO

import numpy as np
import pandas as pd
import streamlit as st

from q4_engine import (
    BOOST_METRICS, DETAIL_COLUMNS, LABELS, METRICS, NUMERIC_DETAIL,
    ORGANIC_METRICS, TARGET_COLUMNS, actuals, input_template_bytes,
    normalize_detail, normalize_targets, quality_checks, read_agency_workbook,
    read_working_copy, report_bytes, scorecard, working_copy_bytes,
)


@st.cache_data(show_spinner=False)
def _read(payload: bytes, agency: str, filename: str):
    return read_agency_workbook(payload, agency, filename)


@st.cache_data(show_spinner=False)
def _report(detail: pd.DataFrame, targets: pd.DataFrame, agencies: tuple[str, ...], full_detail: pd.DataFrame):
    return report_bytes(detail, targets, list(agencies), full_detail)


@st.cache_data(show_spinner=False)
def _working_copy(detail: pd.DataFrame, targets: pd.DataFrame, agencies: tuple[str, ...]):
    return working_copy_bytes(detail, targets, list(agencies))


@st.cache_data(show_spinner=False)
def _restore(payload: bytes):
    return read_working_copy(payload)


def _blank_detail(agencies: list[str]) -> pd.DataFrame:
    rows = []
    for agency in agencies:
        for delivery in ("Organic", "Boost"):
            row = {c: (True if c == "Included" else np.nan if c in NUMERIC_DETAIL or c == "Source_Row" else "") for c in DETAIL_COLUMNS}
            row.update({"Agency": agency, "Delivery_Type": delivery})
            rows.append(row)
    return pd.DataFrame(rows, columns=DETAIL_COLUMNS)


def _blank_targets(agencies: list[str]) -> pd.DataFrame:
    return pd.DataFrame([{"Agency": agency, "Delivery_Type": delivery, "Planned_KOC_Count": np.nan, **{m: np.nan for m in METRICS}}
                         for agency in agencies for delivery in ("Organic", "Boost")], columns=TARGET_COLUMNS)


def _fill_targets(loaded: pd.DataFrame, agencies: list[str]) -> pd.DataFrame:
    base = _blank_targets(agencies)
    if loaded.empty:
        return base
    loaded = normalize_targets(loaded)
    for idx, row in base.iterrows():
        match = loaded[loaded["Agency"].eq(row["Agency"]) & loaded["Delivery_Type"].eq(row["Delivery_Type"])]
        if not match.empty:
            for metric in ["Planned_KOC_Count", *METRICS]:
                base.at[idx, metric] = match.iloc[-1][metric]
    return base


def _fmt(value, decimals=0):
    return "—" if value is None or pd.isna(value) else f"{value:,.{decimals}f}"


def _display_scorecard(frame: pd.DataFrame) -> pd.DataFrame:
    shown = frame.copy()
    for col in shown.columns[1:]:
        shown[col] = [
            "—" if pd.isna(value) else (f"{value:.0%}" if row == "達成" else f"{value:,.1f}" if col in {"CPM", "CPC", "CPE", "EC効果単価"} else f"{value:,.0f}")
            for row, value in zip(shown["项目"], shown[col])
        ]
    return shown


def _agency_overview(detail: pd.DataFrame, targets: pd.DataFrame, agencies: list[str]) -> pd.DataFrame:
    rows = []
    for agency in agencies:
        for delivery in ("Organic", "Boost"):
            subset = detail[detail["Agency"].eq(agency) & detail["Delivery_Type"].eq(delivery)]
            vals = actuals(subset)
            card = scorecard(detail, targets, delivery, agency)
            imp_rate = card.loc[card["项目"].eq("達成"), LABELS["Impressions"]].iloc[0]
            plan = targets[targets["Agency"].eq(agency) & targets["Delivery_Type"].eq(delivery)]
            planned_count = plan.iloc[-1]["Planned_KOC_Count"] if not plan.empty else np.nan
            rows.append({"机构": agency, "类型": delivery, "计划KOC人数": planned_count, "实际KOC人数": subset["KOC"].nunique(),
                         "投稿数": vals["Posts"], "金額": vals["Amount"], "曝光": vals["Impressions"],
                         "互动": vals["Engagement"], "CPM": vals["CPM"], "CPE": vals["CPE"], "曝光达成率": imp_rate})
    return pd.DataFrame(rows)


def main():
    st.set_page_config(page_title="Q4 KOC Campaign Control", page_icon="◈", layout="wide", initial_sidebar_state="expanded")
    st.markdown("""
    <style>
    :root {--ink:#17352e;--muted:#687c72;--green:#24745b;--line:#e1e9e4;--light:#f6faf7;}
    .block-container {max-width:1540px;padding:1.6rem 2.5rem 4rem;}
    section[data-testid="stSidebar"] {background:var(--light);border-right:1px solid var(--line);}
    h1,h2,h3 {color:var(--ink);letter-spacing:-.025em;}
    h1 {font-size:2rem;} h2 {font-size:1.3rem;margin-top:1.4rem;}
    div[data-testid="stMetric"] {background:white;border:1px solid var(--line);border-radius:16px;padding:14px 18px;box-shadow:0 2px 12px #17352e0b;}
    div[data-testid="stMetricValue"] {color:var(--ink);font-size:1.6rem;}
    .eyebrow {font-size:.72rem;letter-spacing:.14em;color:var(--green);font-weight:800;text-transform:uppercase;}
    .note {color:var(--muted);font-size:.9rem;}
    </style>""", unsafe_allow_html=True)

    with st.sidebar:
        st.markdown("<div class='eyebrow'>KOC CAMPAIGN CONTROL</div>", unsafe_allow_html=True)
        st.subheader("跨电脑继续编辑")
        saved_file = st.file_uploader("恢复工作副本或之前下载的报告", type=["xlsx"], key="working_copy_upload")
        st.caption("在另一台电脑上传工作副本，即可恢复明细、KPI 和统计勾选状态。")
        st.divider()
        agency_names = []
        uploads = []
        if saved_file is None:
            st.subheader("三家机构数据")
            for i in range(3):
                name = st.text_input(f"机构 {i + 1} 名称", value=f"机构{chr(65+i)}", key=f"agency_name_{i}").strip()
                agency_names.append(name or f"机构{chr(65+i)}")
                uploads.append(st.file_uploader(f"机构 {i + 1} Excel", type=["xlsx", "xls"], key=f"agency_upload_{i}"))
        else:
            st.success("已选择工作副本；下方会显示恢复后的三家机构。")
        st.divider()
        st.download_button("下载三家机构输入模板", input_template_bytes(), "三家机构KOC输入模板.xlsx")
        st.caption("支持你现有 Q4 圣诞工作簿的 KOC Performance、KOC Ad Boost，以及标准输入表。")

    st.title("Q4 圣诞 KOC 效果看板")
    st.caption("三家机构 · Organic / Boosting · KPI / 実績 / 達成 · 全量 KOC 明细")
    if saved_file is not None:
        payload = saved_file.getvalue()
        try:
            detail_base, targets_base, agency_names = _restore(payload)
        except Exception as exc:
            st.error(f"无法恢复工作副本：{exc}")
            st.stop()
        source_key = hashlib.sha256(payload).hexdigest()[:12]
        audit = pd.DataFrame()
        source_label = "工作副本"
        st.caption("已恢复机构：" + " · ".join(agency_names))
    else:
        if len(set(agency_names)) != 3:
            st.error("三家机构名称必须不同，请先在左侧修改。")
            st.stop()
        detail_parts, target_parts, audit_parts = [], [], []
        hashes = []
        for agency, file in zip(agency_names, uploads):
            if file is None:
                hashes.append(f"{agency}:empty")
                continue
            payload = file.getvalue()
            hashes.append(f"{agency}:{hashlib.sha256(payload).hexdigest()}")
            detail, targets, audit = _read(payload, agency, file.name)
            detail_parts.append(detail)
            target_parts.append(targets)
            audit_parts.append(audit)
        source_key = hashlib.sha256("|".join(hashes).encode()).hexdigest()[:12]
        detail_base = pd.concat(detail_parts, ignore_index=True) if detail_parts else _blank_detail(agency_names)
        targets_base = _fill_targets(pd.concat(target_parts, ignore_index=True) if target_parts else pd.DataFrame(columns=TARGET_COLUMNS), agency_names)
        audit = pd.concat(audit_parts, ignore_index=True) if audit_parts else pd.DataFrame()
        source_label = f"机构原始文件 {sum(f is not None for f in uploads)} 个"
        if not all(uploads):
            st.info(f"已上传 {sum(f is not None for f in uploads)} / 3 家机构。未上传的机构可以先在下方直接输入明细和 KPI；整体结果会标为当前已录入数据。")

    st.markdown("<div class='eyebrow'>01 / DATA INPUT</div>", unsafe_allow_html=True)
    st.header("机构数据与 KPI 目标")
    st.caption("双击单元格可修改，也可从 Excel 复制多行粘贴。修改只保存在当前浏览器会话；换电脑前请下载工作副本。")
    with st.expander("三家机构 KPI 目标（每机构 Organic 和 Boosting 各一行）", expanded=True):
        target_edited = st.data_editor(targets_base, num_rows="fixed", hide_index=True, width="stretch", key=f"targets_{source_key}")
    with st.expander("三家机构 KOC 全量明细（含费用、EC、店铺、链接）", expanded=True):
        st.caption("金額、CPM、CPC、CPE按「費用（AC費別）」汇总；「費用」原值同时保留供核对。取消 Included 勾选可保留该条明细但不计入本期実績。")
        disabled = ["Source_File", "Source_Sheet", "Source_Row"]
        detail_edited = st.data_editor(detail_base, num_rows="dynamic", hide_index=True, height=500, width="stretch", disabled=disabled,
                                       column_config={"Included": st.column_config.CheckboxColumn("纳入统计", default=True)}, key=f"detail_{source_key}")

    full_detail = normalize_detail(detail_edited)
    detail = full_detail[full_detail["Included"]].copy()
    targets = normalize_targets(target_edited)
    valid_fee = int(detail["Fee_Excl_AC_HKD"].notna().sum()) if not detail.empty else 0
    st.caption(f"当前纳入统计 {len(detail):,} / {len(full_detail):,} 条 KOC 明细 · 已识别不含 AC 费用 {valid_fee:,} 条 · 来源：{source_label}")

    st.divider()
    st.markdown("<div class='eyebrow'>02 / EXECUTIVE OVERVIEW</div>", unsafe_allow_html=True)
    st.header("三家机构整体表现")
    all_vals = actuals(detail)
    organic_vals = actuals(detail[detail["Delivery_Type"].eq("Organic")])
    boost_vals = actuals(detail[detail["Delivery_Type"].eq("Boost")])
    cols = st.columns(6)
    cols[0].metric("KOC人数", _fmt(detail["KOC"].nunique()))
    cols[1].metric("总投稿数", _fmt(all_vals["Posts"]))
    cols[2].metric("两类费用合计（AC費別）", f"HK$ {_fmt(all_vals['Amount'])}")
    cols[3].metric("两类曝光相加", _fmt(all_vals["Impressions"]))
    cols[4].metric("两类互动相加", _fmt(all_vals["Engagement"]))
    cols[5].metric("两类合计 CPE", _fmt(all_vals["CPE"], 2))
    st.caption("Organic 与 Boost 各自的正式 KPI 见下方两张总表。若 Boost 提供累计口径，两类直接相加可能重复，请先在明细中填写 Boost_Basis 并核对。")
    c1, c2 = st.columns(2)
    c1.metric("Organic 曝光", _fmt(organic_vals["Impressions"]))
    c2.metric("Boosting 曝光", _fmt(boost_vals["Impressions"]))

    st.divider()
    st.markdown("<div class='eyebrow'>03 / CONSOLIDATED KPI</div>", unsafe_allow_html=True)
    st.header("三个机构整体 KPI／実績／達成")
    st.caption("三家机构的目标量和実績分别求和；CPM、CPC、CPE 等比率从合计费用与合计效果重新计算，不平均机构百分比。")
    st.subheader("Organic 总表")
    st.dataframe(_display_scorecard(scorecard(detail, targets, "Organic")), hide_index=True, width="stretch")
    st.subheader("Boosting 总表")
    st.dataframe(_display_scorecard(scorecard(detail, targets, "Boost")), hide_index=True, width="stretch")

    st.divider()
    st.markdown("<div class='eyebrow'>04 / AGENCY COMPARISON</div>", unsafe_allow_html=True)
    st.header("三家机构对比")
    overview = _agency_overview(detail, targets, agency_names)
    st.dataframe(overview, hide_index=True, width="stretch")
    chart = overview.dropna(subset=["曝光"])
    if not chart.empty:
        st.bar_chart(chart.pivot(index="机构", columns="类型", values="曝光"), height=300)
    for agency in agency_names:
        with st.expander(f"{agency} · Organic / Boosting 分项 KPI", expanded=False):
            st.markdown("**Organic**")
            st.dataframe(_display_scorecard(scorecard(detail, targets, "Organic", agency)), hide_index=True, width="stretch")
            st.markdown("**Boosting**")
            st.dataframe(_display_scorecard(scorecard(detail, targets, "Boost", agency)), hide_index=True, width="stretch")
            st.markdown("**该机构全部 KOC 明细**")
            st.dataframe(detail[detail["Agency"].eq(agency)], hide_index=True, width="stretch", height=300)

    st.divider()
    st.markdown("<div class='eyebrow'>05 / KOC PERFORMANCE</div>", unsafe_allow_html=True)
    st.header("KOC 表现与数据检查")
    if not detail.empty:
        ranking = detail.copy()
        ranking["KPI_CPM"] = np.where(ranking["Impressions"] > 0, ranking["Fee_Excl_AC_HKD"] / ranking["Impressions"] * 1000, np.nan)
        ranking["KPI_CPE"] = np.where(ranking["Engagement"] > 0, ranking["Fee_Excl_AC_HKD"] / ranking["Engagement"], np.nan)
        top = ranking.sort_values("Impressions", ascending=False).head(10)
        st.dataframe(top[["Agency", "Delivery_Type", "KOC", "Fee_Gross_HKD", "Fee_Excl_AC_HKD", "Impressions", "Engagement", "KPI_CPM", "KPI_CPE", "Post_URL"]], hide_index=True, width="stretch")
    issues = quality_checks(detail, targets, agency_names)
    with st.expander(f"数据质量检查 · {len(issues)} 项", expanded=not issues.empty):
        st.dataframe(issues, hide_index=True, width="stretch")
        if not audit.empty:
            st.dataframe(audit, hide_index=True, width="stretch")

    st.divider()
    st.markdown("<div class='eyebrow'>06 / EXPORT</div>", unsafe_allow_html=True)
    st.header("下载三家机构汇总报告")
    st.caption("报告含整体 Organic、整体 Boosting、每机构两张 KPI 表、全量明细、目标和异常检查。")
    st.download_button("下载可继续编辑的工作副本", _working_copy(full_detail, targets, tuple(agency_names)), "Q4_KOC_工作副本.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("下载 Excel 报告", _report(detail, targets, tuple(agency_names), full_detail), "Q4_三家机构_KOC效果报告.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
