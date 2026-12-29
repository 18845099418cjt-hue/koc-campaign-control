from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any, Iterable
import re

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


AD_COLUMNS = [
    "Agency", "Period", "Campaign", "Block", "Line_Item", "Channel", "Platform",
    "Delivery_Type", "Cost_Incl_AC_HKD", "Cost_Excl_AC_HKD", "Impressions", "Clicks",
    "Likes", "Comments", "Shares", "Saves", "Engagement", "Product_Views",
    "Add_to_Cart", "Purchases", "Related_Revenue_HKD", "KPI_Target", "KPI_Target_Type",
    "Source_File", "Source_Sheet", "Source_Row",
]

KOC_COLUMNS = [
    "Agency", "Period", "Campaign", "KOC_Name", "Platform", "Post_URL", "Post_Type",
    "Cost_HKD", "Boost_Fee_HKD", "Impressions", "Views", "Likes", "Comments", "Shares",
    "Saves", "Engagement", "Product_Views", "Add_to_Cart", "Purchases", "ER", "KPI_Target",
    "Source_File", "Source_Sheet", "Source_Row",
]

ALIASES: dict[str, list[str]] = {
    "line_item": ["项目", "項目", "内容", "内容项目", "内容/项目", "广告项目", "KOC"],
    "campaign": ["campaign", "活动", "活动名称", "项目名称", "campaign name"],
    "cost_incl": ["费用（AC含む）", "費用（AC含む）", "费用AC含む", "cost incl ac", "费用", "費用", "費用（AC費別）"],
    "cost_excl": ["费用（AC费别）", "費用（AC費別）", "费用AC費別", "cost excl ac"],
    "impressions": ["imp", "impressions", "表示回数", "曝光", "曝光量", "views", "Views 閲覧数", "閲覧数"],
    "clicks": ["clicks", "click", "点击", "点击数", "クリック回数"],
    "likes": ["likes", "like", "点赞", "いいね"],
    "comments": ["comments", "comment", "评论", "コメント"],
    "shares": ["shares", "share", "分享", "转发", "shares", "シェア"],
    "saves": ["saves", "save", "收藏", "保存", "保存数"],
    "engagement": ["engagement", "互动", "互动量", "アクション数", "Engagement アクション数"],
    "product_views": ["product view", "product views", "商品閲覧", "商品浏览", "Product View 商品閲覧"],
    "cart": ["add to cart", "购物车", "ショッピングカート", "Add to Cart ショッピングカート"],
    "purchases": ["purchase", "購買", "购买", "Purchase 購買"],
    "revenue": ["相关销售", "関連売上", "销售额", "revenue", "ec相关売上", "EC関連売上"],
    "kpi_target": ["kpi target", "目标", "目标值", "kpi目标"],
    "post_url": ["ig贴文链接", "post url", "投稿链接", "链接", "link"],
    "koc_name": ["koc昵称", "koc name", "koc", "昵称", "博主", "达人昵称", "name"],
    "post_date": ["发布日", "发布日期", "post date", "日期"],
    "post_type": ["post type", "投放类型", "类型", "boost"],
}


def _norm(value: Any) -> str:
    return re.sub(r"[\s_\-/:（）()]+", "", str(value or "").strip().lower())


def _find_col(columns: Iterable[Any], key: str) -> Any | None:
    aliases = [_norm(x) for x in ALIASES.get(key, [])]
    for col in columns:
        name = _norm(col)
        if name in aliases:
            return col
    for col in columns:
        name = _norm(col)
        for alias in aliases:
            if len(alias) >= 3 and alias in name:
                return col
    return None


def to_number(value: Any) -> float | None:
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return None
    text = str(value).strip().replace(",", "").replace("HK$", "").replace("$", "")
    if text in {"", "-", "—", "/", "nan", "None", "#VALUE!", "#N/A"}:
        return None
    multiplier = 1.0
    if text.endswith("万") or text.lower().endswith("w"):
        multiplier = 10000.0
        text = text[:-1]
    elif text.lower().endswith("k"):
        multiplier = 1000.0
        text = text[:-1]
    text = text.replace("%", "")
    try:
        return float(text) * multiplier
    except (TypeError, ValueError):
        return None


def _num_series(series: pd.Series) -> pd.Series:
    return series.map(to_number).astype(float)


def _header_score(row: pd.Series) -> int:
    values = [_norm(x) for x in row.tolist()]
    score = 0
    if any("项目" in x or "項目" in x for x in values):
        score += 5
    if any("koc昵称" in x or "ig贴文链接" in x for x in values):
        score += 5
    for key in ("cost_incl", "impressions", "clicks", "engagement", "post_url", "koc_name"):
        if any(_norm(a) in x for x in values for a in ALIASES[key]):
            score += 1
    return score


def _find_header(raw: pd.DataFrame, max_rows: int = 80) -> tuple[int | None, int]:
    best = (None, 0)
    for idx in range(min(max_rows, len(raw))):
        score = _header_score(raw.iloc[idx])
        if score > best[1]:
            best = (idx, score)
    return best


def _derive_channel(line_item: str) -> str:
    t = line_item.lower()
    if "fb" in t or "ig" in t or "facebook" in t or "instagram" in t:
        return "Meta"
    if "kol" in t:
        return "KOL"
    if "koc" in t:
        return "KOC"
    if "ec" in t or "网店" in t or "購買" in t:
        return "EC"
    if "店" in t:
        return "门店"
    return "其他"


def _derive_delivery(line_item: str) -> str:
    t = line_item.lower()
    return "Boost" if any(token in t for token in ("boost", "投流", "付费", "paid")) else "自然/其他"


def _metric(df: pd.DataFrame, key: str) -> pd.Series:
    col = _find_col(df.columns, key)
    if col is None:
        return pd.Series(np.nan, index=df.index)
    return _num_series(df[col])


def _clean_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\n", " ")).strip()


def _is_total(name: str) -> bool:
    text = _clean_text(name).lower()
    return any(token in text for token in ("合計", "合计", "total", "达成率", "達成", "kpi"))


def _derive_metrics(df: pd.DataFrame) -> pd.DataFrame:
    for col in ["Cost_Incl_AC_HKD", "Cost_Excl_AC_HKD", "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement", "Product_Views", "Add_to_Cart", "Purchases", "Related_Revenue_HKD", "KPI_Target"]:
        if col in df:
            df[col] = _num_series(df[col])
    computed_engagement = df[["Likes", "Comments", "Shares", "Saves"]].fillna(0).sum(axis=1)
    df["Engagement"] = df["Engagement"].fillna(computed_engagement.where(computed_engagement > 0))
    df["CPM"] = np.where(df["Impressions"] > 0, df["Cost_Incl_AC_HKD"] / df["Impressions"] * 1000, np.nan)
    df["CPC"] = np.where(df["Clicks"] > 0, df["Cost_Incl_AC_HKD"] / df["Clicks"], np.nan)
    df["CTR"] = np.where(df["Impressions"] > 0, df["Clicks"] / df["Impressions"], np.nan)
    df["ER"] = np.where(df["Impressions"] > 0, df["Engagement"] / df["Impressions"], np.nan)
    df["CPE"] = np.where(df["Engagement"] > 0, df["Cost_Incl_AC_HKD"] / df["Engagement"], np.nan)
    df["ROI"] = np.where(df["Cost_Incl_AC_HKD"] > 0, df["Related_Revenue_HKD"] / df["Cost_Incl_AC_HKD"], np.nan)
    return df


def read_workbook(source: Any, agency: str | None = None) -> tuple[pd.DataFrame, pd.DataFrame, list[dict[str, Any]]]:
    """Read ad-level rows and KOC rows from a workbook without altering the source."""
    xls = pd.ExcelFile(source)
    ad_rows: list[dict[str, Any]] = []
    koc_rows: list[dict[str, Any]] = []
    checks: list[dict[str, Any]] = []
    source_name = getattr(source, "name", None) or Path(str(source)).name
    agency_name = agency or Path(source_name).stem
    for sheet in xls.sheet_names:
        raw = pd.read_excel(xls, sheet_name=sheet, header=None)
        header_idx, score = _find_header(raw)
        if header_idx is None or score < 4:
            continue
        header = raw.iloc[header_idx].fillna("").map(_clean_text).tolist()
        table = raw.iloc[header_idx + 1:].copy()
        table.columns = [h if h else f"Unnamed_{i}" for i, h in enumerate(header)]
        table = table.dropna(how="all")
        if table.empty:
            continue
        is_koc = _find_col(table.columns, "koc_name") is not None and _find_col(table.columns, "post_url") is not None
        if is_koc:
            for ridx, row in table.iterrows():
                name_col = _find_col(table.columns, "koc_name")
                name = _clean_text(row.get(name_col, ""))
                url_col = _find_col(table.columns, "post_url")
                url = _clean_text(row.get(url_col, ""))
                if not name or not url or name.lower() in {"nan", "none"}:
                    continue
                like = to_number(row.get(_find_col(table.columns, "likes")))
                comment = to_number(row.get(_find_col(table.columns, "comments")))
                share = to_number(row.get(_find_col(table.columns, "shares")))
                save = to_number(row.get(_find_col(table.columns, "saves")))
                eng = to_number(row.get(_find_col(table.columns, "engagement")))
                views = to_number(row.get(_find_col(table.columns, "impressions")))
                fee = to_number(row.get(_find_col(table.columns, "cost_incl")))
                post_type = _clean_text(row.get(_find_col(table.columns, "post_type"), ""))
                koc_rows.append({
                    "Agency": agency_name, "Period": _clean_text(row.get(_find_col(table.columns, "post_date"), "")),
                    "Campaign": sheet, "KOC_Name": name, "Platform": "Instagram", "Post_URL": url,
                    "Post_Type": "Boost" if any(x in post_type.lower() for x in ("boost", "〇", "o")) else "自然/其他",
                    "Cost_HKD": fee, "Boost_Fee_HKD": fee if "Boost" in post_type else np.nan, "Impressions": views, "Views": views,
                    "Likes": like, "Comments": comment, "Shares": share, "Saves": save,
                    "Engagement": eng if eng is not None else sum(x or 0 for x in (like, comment, share, save)),
                    "Product_Views": np.nan, "Add_to_Cart": np.nan, "Purchases": np.nan,
                    "ER": np.nan, "KPI_Target": np.nan, "Source_File": source_name,
                    "Source_Sheet": sheet, "Source_Row": int(ridx) + 1,
                })
            continue
        if _find_col(table.columns, "line_item") is None or _find_col(table.columns, "cost_incl") is None:
            continue
        item_col = _find_col(table.columns, "line_item")
        for ridx, row in table.iterrows():
            item = _clean_text(row.get(item_col, ""))
            if not item or _is_total(item):
                continue
            record = {
                "Agency": agency_name, "Period": "", "Campaign": sheet, "Block": f"Header row {header_idx + 1}",
                "Line_Item": item, "Channel": _derive_channel(item), "Platform": "Meta" if _derive_channel(item) == "Meta" else "",
                "Delivery_Type": _derive_delivery(item), "Cost_Incl_AC_HKD": row.get(_find_col(table.columns, "cost_incl")),
                "Cost_Excl_AC_HKD": row.get(_find_col(table.columns, "cost_excl")), "Impressions": row.get(_find_col(table.columns, "impressions")),
                "Clicks": row.get(_find_col(table.columns, "clicks")), "Likes": row.get(_find_col(table.columns, "likes")),
                "Comments": row.get(_find_col(table.columns, "comments")), "Shares": row.get(_find_col(table.columns, "shares")),
                "Saves": row.get(_find_col(table.columns, "saves")), "Engagement": row.get(_find_col(table.columns, "engagement")),
                "Product_Views": row.get(_find_col(table.columns, "product_views")), "Add_to_Cart": row.get(_find_col(table.columns, "cart")),
                "Purchases": row.get(_find_col(table.columns, "purchases")), "Related_Revenue_HKD": row.get(_find_col(table.columns, "revenue")),
                "KPI_Target": row.get(_find_col(table.columns, "kpi_target")), "KPI_Target_Type": "", "Source_File": source_name,
                "Source_Sheet": sheet, "Source_Row": int(ridx) + 1,
            }
            numeric_values = [to_number(record[k]) for k in ("Cost_Incl_AC_HKD", "Impressions", "Clicks", "Engagement")]
            if any(v is not None for v in numeric_values):
                ad_rows.append(record)
        checks.append({"Source_File": source_name, "Source_Sheet": sheet, "Header_Row": header_idx + 1, "Header_Score": score, "Rows_Read": len(table), "Data_Type": "KOC" if is_koc else "广告项目"})

    ad = pd.DataFrame(ad_rows, columns=AD_COLUMNS)
    koc = pd.DataFrame(koc_rows, columns=KOC_COLUMNS)
    if not ad.empty:
        ad = _derive_metrics(ad)
    if not koc.empty:
        koc["ER"] = np.where(koc["Views"] > 0, koc["Engagement"] / koc["Views"], np.nan)
    return ad, koc, checks


def combine_sources(sources: list[tuple[Any, str]]) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    ads: list[pd.DataFrame] = []
    kocs: list[pd.DataFrame] = []
    checks: list[pd.DataFrame] = []
    for source, agency in sources:
        ad, koc, audit = read_workbook(source, agency)
        if not ad.empty:
            ads.append(ad)
        if not koc.empty:
            kocs.append(koc)
        if audit:
            checks.append(pd.DataFrame(audit))
    return (
        pd.concat(ads, ignore_index=True) if ads else pd.DataFrame(columns=AD_COLUMNS),
        pd.concat(kocs, ignore_index=True) if kocs else pd.DataFrame(columns=KOC_COLUMNS),
        pd.concat(checks, ignore_index=True) if checks else pd.DataFrame(),
    )


def make_template_bytes() -> bytes:
    ad_template = pd.DataFrame(columns=[c for c in AD_COLUMNS if c not in {"Block", "Source_Row"}] + ["Notes"])
    koc_template = pd.DataFrame(columns=[c for c in KOC_COLUMNS if c not in {"Source_Row"}] + ["Notes"])
    dictionary = pd.DataFrame([
        ["Agency", "机构名称", "必填", "三家机构分别填写同一名称"],
        ["Period", "统计周期", "必填", "建议使用 YYYY-MM"],
        ["Campaign", "活动名称", "必填", "例如 Q4 圣诞、NCOOL、GOGO 北海道"],
        ["Delivery_Type", "自然/Boost", "建议", "自然/其他 或 Boost"],
        ["Cost_Incl_AC_HKD", "含AC费用", "建议", "港币，缺失时留空"],
        ["Impressions", "曝光量", "建议", "不要把 Views 与 Impressions 混用"],
        ["Engagement", "互动量", "建议", "优先使用平台原始互动量；没有时用点赞+评论+分享+收藏"],
        ["CPM", "千次曝光成本", "计算", "费用 ÷ 曝光 × 1000"],
        ["CPE", "单次互动成本", "计算", "费用 ÷ 互动量"],
        ["KOC module", "KOC 明细单独导入", "说明", "当前项目先预留，不与广告项目数据混算"],
    ], columns=["Field", "中文含义", "是否必填", "口径说明"])
    targets = pd.DataFrame([
        ["CPM", 50, "越低越好"], ["CPE", 2, "越低越好"], ["CTR", 0.02, "越高越好"], ["ER", 0.05, "越高越好"], ["KPI达成率", 0.8, "越高越好"],
    ], columns=["Metric", "Target", "Direction"])
    readme = pd.DataFrame([["使用步骤"], ["1. 三家机构各自填写 Agency_Ad_Import。"], ["2. 如果有逐条 KOC 数据，再填写 Agency_KOC_Import。"], ["3. 不要把汇总行再次作为明细行导入。"], ["4. 上传到 Dashboard 后先看数据检查，再看机构比较。"]], columns=["说明"])
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        ad_template.to_excel(writer, sheet_name="Agency_Ad_Import", index=False)
        koc_template.to_excel(writer, sheet_name="Agency_KOC_Import", index=False)
        dictionary.to_excel(writer, sheet_name="Metric_Dictionary", index=False)
        targets.to_excel(writer, sheet_name="KPI_Targets", index=False)
        readme.to_excel(writer, sheet_name="README", index=False)
    out.seek(0)
    wb = load_workbook(out)
    header_fill = PatternFill("solid", fgColor="173D2D")
    header_font = Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        if ws.max_row >= 1:
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[1].height = 28
        for col in range(1, ws.max_column + 1):
            values = [str(ws.cell(r, col).value or "") for r in range(1, min(ws.max_row, 8) + 1)]
            width = min(max(max((len(v) for v in values), default=8) + 2, 12), 30)
            ws.column_dimensions[get_column_letter(col)].width = width
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=False)
    result = BytesIO()
    wb.save(result)
    return result.getvalue()


# Standard three-agency workflow constants.
STANDARD_AD_COLUMNS = [
    "Agency", "Period", "Campaign", "Line_Item", "Channel", "Platform", "Delivery_Type",
    "Cost_Incl_AC_HKD", "Cost_Excl_AC_HKD", "Impressions", "Clicks", "Likes", "Comments",
    "Shares", "Saves", "Engagement", "Product_Views", "Add_to_Cart", "Purchases",
    "Related_Revenue_HKD", "KPI_Metric", "KPI_Target", "Source_File", "Source_Sheet", "Source_Row",
]

STANDARD_KOC_COLUMNS = [
    "Agency", "Period", "Campaign", "KOC_ID", "KOC_Name", "Platform", "Content_Type", "Post_URL",
    "Post_Date", "Delivery_Type", "Cost_HKD", "Boost_Start", "Boost_End", "Boost_Basis",
    "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement",
    "KPI_Metric", "KPI_Target", "Member_Post_URL", "Source_File", "Source_Sheet", "Source_Row",
]

AGENCY_CONFIG_COLUMNS = [
    "Agency", "Headcount", "KPI_Threshold", "Organic_Impressions_Target", "Organic_Engagement_Target",
    "Organic_CPE_Target", "Boost_Impressions_Target", "Boost_Engagement_Target", "Boost_CPM_Target",
    "Total_Impressions_Target", "Total_Engagement_Target", "Notes",
]

KPI_RULE_COLUMNS = ["Agency", "Scope", "Metric", "Target", "Direction", "Period", "Notes"]

# Agency files frequently use Chinese labels instead of the canonical template
# headers.  These aliases are applied before the standard sheets are cleaned so
# the fee column is not silently discarded.
STANDARD_ALIASES = {
    "Agency": ["Agency", "机构", "机构名称", "代理商", "agency name"],
    "Period": ["Period", "周期", "统计周期", "月份", "日期"],
    "Campaign": ["Campaign", "活动", "活动名称", "Campaign Name", "项目名称"],
    "Line_Item": ["Line_Item", "广告项目", "项目", "内容", "广告内容", "KOC"],
    "KOC_ID": ["KOC_ID", "KOC ID", "KOCID", "账号ID", "博主ID", "达人ID"],
    "KOC_Name": ["KOC_Name", "KOC名称", "KOC昵称", "昵称", "博主", "达人昵称", "Name"],
    "Post_URL": ["Post_URL", "投稿链接", "贴文链接", "IG贴文链接", "帖子链接", "链接", "Link"],
    "Post_Date": ["Post_Date", "投稿日期", "发布日期", "发布时间", "日期"],
    "Delivery_Type": ["Delivery_Type", "投放类型", "内容类型", "自然/Boost", "自然投稿", "类型", "Boost"],
    "Platform": ["Platform", "平台", "社交平台"],
    "Content_Type": ["Content_Type", "内容类型", "合作内容类型", "形式"],
    "Impressions": ["Impressions", "曝光", "曝光量", "自然曝光", "Boost曝光", "展示量", "IMP"],
    "Clicks": ["Clicks", "点击", "点击量", "点击数"],
    "Likes": ["Likes", "点赞", "点赞数"],
    "Comments": ["Comments", "评论", "评论数"],
    "Shares": ["Shares", "分享", "转发", "分享数"],
    "Saves": ["Saves", "收藏", "收藏数"],
    "Engagement": ["Engagement", "互动", "互动量", "互动总量"],
    "KPI_Target": ["KPI_Target", "KPI目标", "目标", "目标值"],
    "Boost_Basis": ["Boost_Basis", "Boost口径", "累计/增量", "数据口径"],
    "Cost_Incl_AC_HKD": ["费用", "费用HKD", "费用（HKD）", "合作费用", "广告费用", "含AC费用", "总费用", "Cost", "Cost HKD", "Cost_HKD"],
    "Cost_Excl_AC_HKD": ["不含AC费用", "费用（不含AC）", "Cost Excl AC", "Cost_Excl_AC_HKD"],
    "Cost_HKD": ["费用", "费用HKD", "费用（HKD）", "合作费用", "KOC费用", "自然投稿费用", "自然投稿合作费用", "Organic费用", "Boost费用", "Boost Fee", "Cost", "Cost HKD", "Cost_HKD"],
    "Boost_Fee_HKD": ["Boost费用", "Boost Fee", "Boost Fee HKD", "投流费用", "投放费用"],
}


def _coalesce_numeric_columns(df: pd.DataFrame, names: list[str]) -> pd.Series:
    result = pd.Series(np.nan, index=df.index, dtype="float64")
    for name in names:
        if name in df.columns:
            result = result.combine_first(_num_series(df[name]))
    return result


def _apply_standard_aliases(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    """Map common agency labels to canonical fields without changing the source."""
    df = df.copy()
    normalized = {_norm(c): c for c in df.columns}
    for target in columns:
        if target in df.columns and df[target].notna().any():
            continue
        candidates = []
        for alias in STANDARD_ALIASES.get(target, [target]):
            actual = normalized.get(_norm(alias))
            if actual is not None:
                candidates.append(actual)
        # For numeric fee columns, coalesce all matching candidates row by row.
        if target in {"Cost_Incl_AC_HKD", "Cost_Excl_AC_HKD", "Cost_HKD", "Boost_Fee_HKD"} and candidates:
            df[target] = _coalesce_numeric_columns(df, candidates)
        elif target not in df.columns and candidates:
            df[target] = df[candidates[0]]
    # If an agency supplies separate Boost Fee and the main KOC fee is blank,
    # use the Boost fee on Boost rows so cost metrics remain usable.
    if "Cost_HKD" in df.columns and "Boost_Fee_HKD" in df.columns:
        boost_mask = df.get("Delivery_Type", pd.Series("", index=df.index)).astype(str).str.contains("boost|投流", case=False, na=False)
        df.loc[boost_mask, "Cost_HKD"] = _num_series(df.loc[boost_mask, "Cost_HKD"]).fillna(_num_series(df.loc[boost_mask, "Boost_Fee_HKD"]))
    return df


def _standard_frame(xls: pd.ExcelFile, sheet: str, columns: list[str], source_name: str) -> pd.DataFrame:
    try:
        df = pd.read_excel(xls, sheet_name=sheet)
    except Exception:
        return pd.DataFrame(columns=columns)
    df.columns = [str(c).strip() for c in df.columns]
    df = _apply_standard_aliases(df, columns)
    for col in columns:
        if col not in df.columns:
            df[col] = np.nan
    df = df[columns].copy()
    df["Source_File"] = source_name
    df["Source_Sheet"] = sheet
    df["Source_Row"] = np.arange(2, len(df) + 2)
    if "Agency" in df:
        df["Agency"] = df["Agency"].fillna("").astype(str).str.strip().replace({"nan": "", "None": ""})
    return df


def _clean_standard_ad(df: pd.DataFrame) -> pd.DataFrame:
    for c in ["Cost_Incl_AC_HKD", "Cost_Excl_AC_HKD", "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement", "Product_Views", "Add_to_Cart", "Purchases", "Related_Revenue_HKD", "KPI_Target"]:
        df[c] = _num_series(df[c])
    for c in ["Agency", "Period", "Campaign", "Line_Item", "Channel", "Platform", "Delivery_Type", "KPI_Metric"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    df = df[(df["Agency"] != "") & (df["Line_Item"] != "")].copy()
    df["Delivery_Type"] = df["Delivery_Type"].replace({"Organic": "自然投稿", "organic": "自然投稿", "Boost IG": "Boost", "boost": "Boost"})
    df["Channel"] = df["Channel"].replace("", "其他")
    return _derive_metrics(df)


def _clean_standard_koc(df: pd.DataFrame) -> pd.DataFrame:
    for c in ["Cost_HKD", "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement", "KPI_Target"]:
        df[c] = _num_series(df[c])
    for c in ["Agency", "Period", "Campaign", "KOC_ID", "KOC_Name", "Platform", "Content_Type", "Post_URL", "Post_Date", "Delivery_Type", "Boost_Basis", "KPI_Metric", "Member_Post_URL"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    df = df[(df["Agency"] != "") & ((df["KOC_ID"] != "") | (df["KOC_Name"] != ""))].copy()
    df["Delivery_Type"] = df["Delivery_Type"].replace({"Organic": "自然投稿", "organic": "自然投稿", "Boost IG": "Boost", "boost": "Boost"})
    eng = df[["Likes", "Comments", "Shares", "Saves"]].fillna(0).sum(axis=1)
    df["Engagement"] = df["Engagement"].fillna(eng.where(eng > 0))
    df["ER"] = np.where(df["Impressions"] > 0, df["Engagement"] / df["Impressions"], np.nan)
    df["CPM"] = np.where(df["Impressions"] > 0, df["Cost_HKD"] / df["Impressions"] * 1000, np.nan)
    df["CPE"] = np.where(df["Engagement"] > 0, df["Cost_HKD"] / df["Engagement"], np.nan)
    return df


def _config_frame(xls: pd.ExcelFile, default_agency: str | None = None) -> pd.DataFrame:
    if "Agency_Config" in xls.sheet_names:
        cfg = pd.read_excel(xls, sheet_name="Agency_Config")
        for col in AGENCY_CONFIG_COLUMNS:
            if col not in cfg.columns:
                cfg[col] = np.nan
        cfg = cfg[AGENCY_CONFIG_COLUMNS].copy()
        cfg["Agency"] = cfg["Agency"].fillna("").astype(str).str.strip()
        cfg = cfg[cfg["Agency"] != ""]
        for c in AGENCY_CONFIG_COLUMNS[1:-1]:
            cfg[c] = _num_series(cfg[c])
        return cfg
    if default_agency:
        return pd.DataFrame([[default_agency] + [np.nan] * (len(AGENCY_CONFIG_COLUMNS) - 1)], columns=AGENCY_CONFIG_COLUMNS)
    return pd.DataFrame(columns=AGENCY_CONFIG_COLUMNS)


def read_workbook_full(source: Any, agency: str | None = None) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Read either the standard template or a legacy agency workbook."""
    xls = pd.ExcelFile(source)
    source_name = getattr(source, "name", None) or Path(str(source)).name
    if "Agency_Ad_Import" in xls.sheet_names or "Agency_KOC_Import" in xls.sheet_names:
        ad = _clean_standard_ad(_standard_frame(xls, "Agency_Ad_Import", STANDARD_AD_COLUMNS, source_name)) if "Agency_Ad_Import" in xls.sheet_names else pd.DataFrame(columns=STANDARD_AD_COLUMNS)
        koc = _clean_standard_koc(_standard_frame(xls, "Agency_KOC_Import", STANDARD_KOC_COLUMNS, source_name)) if "Agency_KOC_Import" in xls.sheet_names else pd.DataFrame(columns=STANDARD_KOC_COLUMNS)
        cfg = _config_frame(xls, agency)
        rows = []
        for sheet in ["Agency_Ad_Import", "Agency_KOC_Import", "Agency_Config"]:
            if sheet in xls.sheet_names:
                rows.append({"Source_File": source_name, "Source_Sheet": sheet, "Header_Row": 1, "Header_Score": 10, "Rows_Read": len(pd.read_excel(xls, sheet_name=sheet)), "Data_Type": sheet})
        return ad, koc, cfg, pd.DataFrame(rows)
    ad, koc, audits = read_workbook(source, agency)
    cfg = _config_frame(xls, agency)
    return ad, koc, cfg, pd.DataFrame(audits)


def combine_sources_full(sources: list[tuple[Any, str]]) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    ads, kocs, configs, checks = [], [], [], []
    for source, agency in sources:
        ad, koc, cfg, audit = read_workbook_full(source, agency)
        if not ad.empty:
            ads.append(ad)
        if not koc.empty:
            kocs.append(koc)
        if not cfg.empty:
            configs.append(cfg)
        if not audit.empty:
            checks.append(audit)
    return (
        pd.concat(ads, ignore_index=True) if ads else pd.DataFrame(columns=STANDARD_AD_COLUMNS),
        pd.concat(kocs, ignore_index=True) if kocs else pd.DataFrame(columns=STANDARD_KOC_COLUMNS),
        pd.concat(configs, ignore_index=True).drop_duplicates(subset=["Agency"], keep="last") if configs else pd.DataFrame(columns=AGENCY_CONFIG_COLUMNS),
        pd.concat(checks, ignore_index=True) if checks else pd.DataFrame(),
    )


def make_template_bytes() -> bytes:
    """Create the clean three-agency import workbook used by the Dashboard."""
    ad_template = pd.DataFrame(columns=STANDARD_AD_COLUMNS[:-3] + ["Notes"])
    koc_template = pd.DataFrame(columns=STANDARD_KOC_COLUMNS[:-3] + ["Notes"])
    config = pd.DataFrame([
        ["机构A", 20, 0.8, 1000000, 20000, 5, 2000000, 50000, 50, 3000000, 70000, "填写每家机构自己的目标"],
        ["机构B", 30, 0.8, 1500000, 30000, 5, 2500000, 70000, 50, 4000000, 100000, "人数不同，目标可不同"],
        ["机构C", 10, 0.8, 500000, 10000, 5, 1000000, 25000, 50, 1500000, 35000, "示例值，请替换"],
    ], columns=AGENCY_CONFIG_COLUMNS)
    rules = pd.DataFrame([
        ["机构A", "Organic", "Impressions", 1000000, "higher", "每周", ""],
        ["机构A", "Boost", "Impressions", 2000000, "higher", "每周", ""],
        ["机构B", "Organic", "Engagement", 30000, "higher", "每周", ""],
        ["机构C", "Boost", "CPM", 50, "lower", "每周", ""],
    ], columns=KPI_RULE_COLUMNS)
    dictionary = pd.DataFrame([
        ["Agency", "机构名称", "必填", "必须是三家机构中的一家"],
        ["Headcount", "机构负责的KOC人数", "必填", "用于人均比较，不作为整体达成率分母"],
        ["Delivery_Type", "自然投稿或Boost", "必填", "自然投稿 / Boost"],
        ["Boost_Basis", "Boost累计或增量口径", "必填", "累计 / 增量，口径不明则不进入正式汇总"],
        ["KPI_Target", "KPI目标值", "建议", "优先从 Agency_Config / KPI_Rules 管理"],
        ["Member_Post_URL", "会员投稿链接", "可选", "保留在明细，不进入汇总"],
        ["CPM", "千次曝光成本", "计算", "费用 ÷ 曝光 × 1000"],
        ["CPE", "单次互动成本", "计算", "费用 ÷ 互动"],
        ["KPI达成率", "实际值 ÷ 目标值", "计算", "低值更好指标使用目标值 ÷ 实际值"],
    ], columns=["Field", "中文含义", "是否必填", "口径说明"])
    readme = pd.DataFrame([["使用步骤"], ["1. 在 Agency_Config 填写三家机构名称、人数及各自 KPI 目标。"], ["2. 各机构在 Agency_Ad_Import 填写广告项目，在 Agency_KOC_Import 填写每位 KOC 的自然/Boost明细。"], ["3. 一条投稿可以有两行：Delivery_Type=自然投稿 和 Delivery_Type=Boost。"], ["4. Boost_Basis 必须填写累计或增量，口径不明的数据进入异常清单。"], ["5. Member_Post_URL 只留在明细，不进入机构/整体汇总。"]], columns=["说明"])
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        ad_template.to_excel(writer, sheet_name="Agency_Ad_Import", index=False)
        koc_template.to_excel(writer, sheet_name="Agency_KOC_Import", index=False)
        config.to_excel(writer, sheet_name="Agency_Config", index=False)
        rules.to_excel(writer, sheet_name="KPI_Rules", index=False)
        dictionary.to_excel(writer, sheet_name="Metric_Dictionary", index=False)
        readme.to_excel(writer, sheet_name="README", index=False)
    out.seek(0)
    wb = load_workbook(out)
    header_fill = PatternFill("solid", fgColor="173D2D")
    header_font = Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 30
        for col in range(1, ws.max_column + 1):
            values = [str(ws.cell(r, col).value or "") for r in range(1, min(ws.max_row, 8) + 1)]
            ws.column_dimensions[get_column_letter(col)].width = min(max(max((len(v) for v in values), default=8) + 2, 12), 32)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=False)
    result = BytesIO()
    wb.save(result)
    return result.getvalue()


# ---------------------------------------------------------------------------
# Standard three-agency workflow
# ---------------------------------------------------------------------------

STANDARD_AD_COLUMNS = [
    "Agency", "Period", "Campaign", "Line_Item", "Channel", "Platform", "Delivery_Type",
    "Cost_Incl_AC_HKD", "Cost_Excl_AC_HKD", "Impressions", "Clicks", "Likes", "Comments",
    "Shares", "Saves", "Engagement", "Product_Views", "Add_to_Cart", "Purchases",
    "Related_Revenue_HKD", "KPI_Metric", "KPI_Target", "Source_File", "Source_Sheet", "Source_Row",
]

STANDARD_KOC_COLUMNS = [
    "Agency", "Period", "Campaign", "KOC_ID", "KOC_Name", "Platform", "Content_Type", "Post_URL",
    "Post_Date", "Delivery_Type", "Cost_HKD", "Boost_Start", "Boost_End", "Boost_Basis",
    "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement",
    "KPI_Metric", "KPI_Target", "Member_Post_URL", "Source_File", "Source_Sheet", "Source_Row",
]

AGENCY_CONFIG_COLUMNS = [
    "Agency", "Headcount", "KPI_Threshold", "Organic_Impressions_Target", "Organic_Engagement_Target",
    "Organic_CPE_Target", "Boost_Impressions_Target", "Boost_Engagement_Target", "Boost_CPM_Target",
    "Total_Impressions_Target", "Total_Engagement_Target", "Notes",
]

KPI_RULE_COLUMNS = ["Agency", "Scope", "Metric", "Target", "Direction", "Period", "Notes"]


def _standard_frame(xls: pd.ExcelFile, sheet: str, columns: list[str], source_name: str) -> pd.DataFrame:
    try:
        df = pd.read_excel(xls, sheet_name=sheet)
    except Exception:
        return pd.DataFrame(columns=columns)
    df.columns = [str(c).strip() for c in df.columns]
    df = _apply_standard_aliases(df, columns)
    for col in columns:
        if col not in df.columns:
            df[col] = np.nan
    df = df[columns].copy()
    df["Source_File"] = source_name
    df["Source_Sheet"] = sheet
    df["Source_Row"] = np.arange(2, len(df) + 2)
    if "Agency" in df:
        df["Agency"] = df["Agency"].astype(str).str.strip().replace({"nan": "", "None": ""})
    return df


def _clean_standard_ad(df: pd.DataFrame) -> pd.DataFrame:
    for c in ["Cost_Incl_AC_HKD", "Cost_Excl_AC_HKD", "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement", "Product_Views", "Add_to_Cart", "Purchases", "Related_Revenue_HKD", "KPI_Target"]:
        df[c] = _num_series(df[c])
    for c in ["Agency", "Period", "Campaign", "Line_Item", "Channel", "Platform", "Delivery_Type", "KPI_Metric"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    df = df[(df["Agency"] != "") & (df["Line_Item"] != "")].copy()
    df["Delivery_Type"] = df["Delivery_Type"].replace({"Organic": "自然投稿", "organic": "自然投稿", "Boost IG": "Boost", "boost": "Boost"})
    df["Channel"] = df["Channel"].replace("", "其他")
    return _derive_metrics(df)


def _clean_standard_koc(df: pd.DataFrame) -> pd.DataFrame:
    for c in ["Cost_HKD", "Impressions", "Clicks", "Likes", "Comments", "Shares", "Saves", "Engagement", "KPI_Target"]:
        df[c] = _num_series(df[c])
    for c in ["Agency", "Period", "Campaign", "KOC_ID", "KOC_Name", "Platform", "Content_Type", "Post_URL", "Post_Date", "Delivery_Type", "Boost_Basis", "KPI_Metric", "Member_Post_URL"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    df = df[(df["Agency"] != "") & ((df["KOC_ID"] != "") | (df["KOC_Name"] != ""))].copy()
    df["Delivery_Type"] = df["Delivery_Type"].replace({"Organic": "自然投稿", "organic": "自然投稿", "Boost IG": "Boost", "boost": "Boost"})
    eng = df[["Likes", "Comments", "Shares", "Saves"]].fillna(0).sum(axis=1)
    df["Engagement"] = df["Engagement"].fillna(eng.where(eng > 0))
    df["ER"] = np.where(df["Impressions"] > 0, df["Engagement"] / df["Impressions"], np.nan)
    df["CPM"] = np.where(df["Impressions"] > 0, df["Cost_HKD"] / df["Impressions"] * 1000, np.nan)
    df["CPE"] = np.where(df["Engagement"] > 0, df["Cost_HKD"] / df["Engagement"], np.nan)
    return df


def _config_frame(xls: pd.ExcelFile, default_agency: str | None = None) -> pd.DataFrame:
    if "Agency_Config" in xls.sheet_names:
        cfg = pd.read_excel(xls, sheet_name="Agency_Config")
        for col in AGENCY_CONFIG_COLUMNS:
            if col not in cfg.columns:
                cfg[col] = np.nan
        cfg = cfg[AGENCY_CONFIG_COLUMNS].copy()
        cfg["Agency"] = cfg["Agency"].fillna("").astype(str).str.strip()
        cfg = cfg[cfg["Agency"] != ""]
        for c in AGENCY_CONFIG_COLUMNS[1:-1]:
            cfg[c] = _num_series(cfg[c])
        return cfg
    if default_agency:
        return pd.DataFrame([[default_agency] + [np.nan] * (len(AGENCY_CONFIG_COLUMNS) - 1)], columns=AGENCY_CONFIG_COLUMNS)
    return pd.DataFrame(columns=AGENCY_CONFIG_COLUMNS)


def read_workbook_full(source: Any, agency: str | None = None) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Read either the standard template or a legacy agency workbook."""
    xls = pd.ExcelFile(source)
    source_name = getattr(source, "name", None) or Path(str(source)).name
    if "Agency_Ad_Import" in xls.sheet_names or "Agency_KOC_Import" in xls.sheet_names:
        ad = _clean_standard_ad(_standard_frame(xls, "Agency_Ad_Import", STANDARD_AD_COLUMNS, source_name)) if "Agency_Ad_Import" in xls.sheet_names else pd.DataFrame(columns=STANDARD_AD_COLUMNS)
        koc = _clean_standard_koc(_standard_frame(xls, "Agency_KOC_Import", STANDARD_KOC_COLUMNS, source_name)) if "Agency_KOC_Import" in xls.sheet_names else pd.DataFrame(columns=STANDARD_KOC_COLUMNS)
        cfg = _config_frame(xls, agency)
        checks = pd.DataFrame([{"Source_File": source_name, "Source_Sheet": s, "Header_Row": 1, "Header_Score": 10, "Rows_Read": len(pd.read_excel(xls, sheet_name=s)), "Data_Type": s} for s in xls.sheet_names if s in {"Agency_Ad_Import", "Agency_KOC_Import", "Agency_Config"}])
        return ad, koc, cfg, checks
    ad, koc, audits = read_workbook(source, agency)
    cfg = _config_frame(xls, agency)
    return ad, koc, cfg, pd.DataFrame(audits)


def combine_sources_full(sources: list[tuple[Any, str]]) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    ads, kocs, configs, checks = [], [], [], []
    for source, agency in sources:
        ad, koc, cfg, audit = read_workbook_full(source, agency)
        if not ad.empty:
            ads.append(ad)
        if not koc.empty:
            kocs.append(koc)
        if not cfg.empty:
            configs.append(cfg)
        if not audit.empty:
            checks.append(audit)
    return (
        pd.concat(ads, ignore_index=True) if ads else pd.DataFrame(columns=STANDARD_AD_COLUMNS),
        pd.concat(kocs, ignore_index=True) if kocs else pd.DataFrame(columns=STANDARD_KOC_COLUMNS),
        pd.concat(configs, ignore_index=True).drop_duplicates(subset=["Agency"], keep="last") if configs else pd.DataFrame(columns=AGENCY_CONFIG_COLUMNS),
        pd.concat(checks, ignore_index=True) if checks else pd.DataFrame(),
    )


def make_template_bytes() -> bytes:
    ad_template = pd.DataFrame(columns=STANDARD_AD_COLUMNS[:-3] + ["Notes"])
    koc_template = pd.DataFrame(columns=STANDARD_KOC_COLUMNS[:-3] + ["Notes"])
    config = pd.DataFrame([
        ["机构A", 20, 0.8, 1000000, 20000, 5, 2000000, 50000, 50, 3000000, 70000, "填写每家机构自己的目标"],
        ["机构B", 30, 0.8, 1500000, 30000, 5, 2500000, 70000, 50, 4000000, 100000, "人数不同，目标可不同"],
        ["机构C", 10, 0.8, 500000, 10000, 5, 1000000, 25000, 50, 1500000, 35000, "示例值，请替换"],
    ], columns=AGENCY_CONFIG_COLUMNS)
    rules = pd.DataFrame([
        ["机构A", "Organic", "Impressions", 1000000, "higher", "每周", ""],
        ["机构A", "Boost", "Impressions", 2000000, "higher", "每周", ""],
        ["机构B", "Organic", "Engagement", 30000, "higher", "每周", ""],
        ["机构C", "Boost", "CPM", 50, "lower", "每周", ""],
    ], columns=KPI_RULE_COLUMNS)
    dictionary = pd.DataFrame([
        ["Agency", "机构名称", "必填", "必须是三家机构中的一家"],
        ["Headcount", "机构负责的KOC人数", "必填", "用于人均比较，不作为整体达成率分母"],
        ["Delivery_Type", "自然投稿或Boost", "必填", "自然投稿 / Boost"],
        ["Boost_Basis", "Boost累计或增量口径", "必填", "累计 / 增量，口径不明则不进入正式汇总"],
        ["KPI_Target", "KPI目标值", "建议", "优先从 Agency_Config / KPI_Rules 管理"],
        ["Member_Post_URL", "会员投稿链接", "可选", "保留在明细，不进入汇总"],
        ["CPM", "千次曝光成本", "计算", "费用 ÷ 曝光 × 1000"],
        ["CPE", "单次互动成本", "计算", "费用 ÷ 互动"],
        ["KPI达成率", "实际值 ÷ 目标值", "计算", "低值更好指标使用目标值 ÷ 实际值"],
    ], columns=["Field", "中文含义", "是否必填", "口径说明"])
    readme = pd.DataFrame([["使用步骤"], ["1. 在 Agency_Config 填写三家机构名称、人数及各自 KPI 目标。"], ["2. 各机构在 Agency_Ad_Import 填写广告项目，在 Agency_KOC_Import 填写每位 KOC 的自然/Boost明细。"], ["3. 一条投稿可以有两行：Delivery_Type=自然投稿 和 Delivery_Type=Boost。"], ["4. Boost_Basis 必须填写累计或增量，口径不明的数据进入异常清单。"], ["5. Member_Post_URL 只留在明细，不进入机构/整体汇总。"]], columns=["说明"])
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        ad_template.to_excel(writer, sheet_name="Agency_Ad_Import", index=False)
        koc_template.to_excel(writer, sheet_name="Agency_KOC_Import", index=False)
        config.to_excel(writer, sheet_name="Agency_Config", index=False)
        rules.to_excel(writer, sheet_name="KPI_Rules", index=False)
        dictionary.to_excel(writer, sheet_name="Metric_Dictionary", index=False)
        readme.to_excel(writer, sheet_name="README", index=False)
    out.seek(0)
    wb = load_workbook(out)
    header_fill = PatternFill("solid", fgColor="173D2D")
    header_font = Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 30
        for col in range(1, ws.max_column + 1):
            values = [str(ws.cell(r, col).value or "") for r in range(1, min(ws.max_row, 8) + 1)]
            ws.column_dimensions[get_column_letter(col)].width = min(max(max((len(v) for v in values), default=8) + 2, 12), 32)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=False)
    result = BytesIO()
    wb.save(result)
    return result.getvalue()
