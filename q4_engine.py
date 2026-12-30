"""Q4 KOC agency import, KPI scorecards and report output.

The source keeps both gross fee (費用) and fee excluding AC (費用（AC費別）).
The supplied Organic/Boosting KPI scorecards use the latter for amount and
cost rates. Missing source values stay missing; they are never invented.
"""

from __future__ import annotations

from io import BytesIO
import re
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


METRICS = ["Posts", "Amount", "Impressions", "Clicks", "Engagement", "CPM", "CPC", "CPE", "Product_Views", "Add_to_Cart", "Purchases", "EC_Effect", "EC_Effect_Cost"]
ORGANIC_METRICS = ["Posts", "Amount", "Impressions", "Clicks", "Engagement", "CPM", "CPC", "CPE", "EC_Effect", "EC_Effect_Cost"]
BOOST_METRICS = METRICS
LOWER_BETTER = {"CPM", "CPC", "CPE", "EC_Effect_Cost"}
LABELS = {
    "Posts": "投稿数", "Amount": "金額", "Impressions": "imp", "Clicks": "clicks",
    "Engagement": "Engagement", "CPM": "CPM", "CPC": "CPC", "CPE": "CPE",
    "Product_Views": "Product view", "Add_to_Cart": "Add to Cart", "Purchases": "Purchase",
    "EC_Effect": "EC效果", "EC_Effect_Cost": "EC効果単価",
}
DETAIL_COLUMNS = [
    "Included", "Agency", "Delivery_Type", "Boost_Basis", "KOC", "Fee_Gross_HKD", "Fee_Excl_AC_HKD", "Impressions",
    "Clicks", "Engagement", "Likes", "Comments", "Shares", "Saves", "Product_Views",
    "Add_to_Cart", "Purchases", "EC_Effect", "EC_Revenue_HKD", "Store_Visits",
    "Store_Purchases", "Store_Revenue_HKD", "Related_Revenue_HKD", "Period_Revenue_HKD",
    "New_Member_Revenue_HKD", "Existing_Member_Revenue_HKD", "New_Members", "Customer_Value_HKD",
    "EC_Customer_Value_HKD", "Source_CPM", "Source_CTR", "Source_CPC", "Source_Engagement_Rate",
    "Source_CPE", "Source_EC_Effect_Cost", "Source_EC_Cart_Purchase_Cost", "Source_EC_ROI",
    "Store_Visit_Rate", "Store_Purchase_Rate", "Period_Revenue_Share", "Source_ROI",
    "Post_URL", "Source_Errors", "Source_File", "Source_Sheet", "Source_Row",
]
NUMERIC_DETAIL = [c for c in DETAIL_COLUMNS if c not in {"Included", "Agency", "Delivery_Type", "Boost_Basis", "KOC", "Post_URL", "Source_Errors", "Source_File", "Source_Sheet", "Source_Row"}]
TARGET_COLUMNS = ["Agency", "Delivery_Type", "Planned_KOC_Count", *METRICS]


def _norm(value: Any) -> str:
    return re.sub(r"[\s_\-/:（）()\[\]　\"'＋+]+", "", str(value or "").strip().lower())


def _number(value: Any) -> float:
    if value is None or pd.isna(value):
        return np.nan
    if isinstance(value, (int, float, np.number)):
        return float(value)
    text = str(value).strip().replace(",", "").replace(" ", "").replace("HK$", "").replace("$", "")
    if text in {"", "-", "—", "－", "#REF!", "#N/A", "#VALUE!", "nan", "None"}:
        return np.nan
    try:
        if text.endswith("%"):
            return float(text[:-1]) / 100
        return float(text)
    except ValueError:
        return np.nan


def _pick(row: list[Any], header: list[Any], *aliases: str) -> Any:
    names = [_norm(x) for x in header]
    for alias in aliases:
        key = _norm(alias)
        if key in names:
            return row[names.index(key)]
    return None


def _header_type(row: list[Any]) -> bool:
    names = {_norm(x) for x in row}
    return "koc" in names and any(x in names for x in ("費用", "费用", "costhkd", "feegrosshkd")) and any("閲覧数" in x or x in {"impressions", "imp表示回数", "views"} for x in names)


def _delivery(text: Any, default: str = "Organic") -> str:
    return "Boost" if "boost" in str(text or "").lower() or "投流" in str(text or "") else default


def _row_to_detail(row: list[Any], header: list[Any], agency: str, delivery: str, filename: str, sheet: str, row_number: int) -> dict[str, Any]:
    name = _pick(row, header, "KOC", "KOC名称", "KOC_Name", "KOC昵称")
    record: dict[str, Any] = {
        "Included": True, "Agency": agency, "Delivery_Type": delivery,
        "Boost_Basis": str(_pick(row, header, "Boost_Basis", "Boost口径", "累计/增量") or "").strip(),
        "KOC": str(name or "").strip(),
        "Fee_Gross_HKD": _number(_pick(row, header, "費用", "费用", "Cost_HKD", "Fee_Gross_HKD", "合作费用")),
        "Fee_Excl_AC_HKD": _number(_pick(row, header, "費用（AC費別）", "费用（AC费别）", "Cost_Excl_AC_HKD", "Fee_Excl_AC_HKD")),
        "Impressions": _number(_pick(row, header, "Views\n閲覧数", "IMP\n表示回数", "閲覧数", "Impressions", "曝光量", "imp")),
        "Clicks": _number(_pick(row, header, "Clicks\nクリック回数", "Clicks", "点击量")),
        "Engagement": _number(_pick(row, header, "Engagement\nアクション数", "Engagement", "互动量")),
        "Likes": _number(_pick(row, header, "Likes\nいいね", "Likes", "点赞数")),
        "Comments": _number(_pick(row, header, "Comments\nコメント", "Comments", "评论数")),
        "Shares": _number(_pick(row, header, "Shares\n転送", "Shares", "分享数")),
        "Saves": _number(_pick(row, header, "Saves\n保存", "Saves", "收藏数")),
        "Product_Views": _number(_pick(row, header, "Product View\n商品閲覧", "Product View", "Product_Views")),
        "Add_to_Cart": _number(_pick(row, header, "Add to Cart\nショッピングカート", "Add to Cart", "Add to Chart", "Add_to_Cart")),
        "Purchases": _number(_pick(row, header, "Purchase\n購買", "Purchase", "Purchases")),
        "EC_Effect": _number(_pick(row, header, "EC効果", "EC效果", "EC_Effect")),
        "EC_Revenue_HKD": _number(_pick(row, header, "EC関連売上", "EC_Revenue_HKD")),
        "Store_Visits": _number(_pick(row, header, "入店人数", "Store_Visits")),
        "Store_Purchases": _number(_pick(row, header, "買上げ人数", "Store_Purchases")),
        "Store_Revenue_HKD": _number(_pick(row, header, "店舗関連売上", "Store_Revenue_HKD")),
        "Related_Revenue_HKD": _number(_pick(row, header, "関連売上合計", "Related_Revenue_HKD")),
        "Period_Revenue_HKD": _number(_pick(row, header, "期間売上", "Period_Revenue_HKD")),
        "New_Member_Revenue_HKD": _number(_pick(row, header, "新規会員売上", "New_Member_Revenue_HKD")),
        "Existing_Member_Revenue_HKD": _number(_pick(row, header, "既存会員売上", "Existing_Member_Revenue_HKD")),
        "New_Members": _number(_pick(row, header, "新規会員純増", "New_Members")),
        "Customer_Value_HKD": _number(_pick(row, header, "客単価", "Customer_Value_HKD")),
        "EC_Customer_Value_HKD": _number(_pick(row, header, "EC客単価", "EC_Customer_Value_HKD")),
        "Source_CPM": _number(_pick(row, header, "CPM\n千回単価", "CPM\n千回単価/CPV", "Source_CPM")),
        "Source_CTR": _number(_pick(row, header, "CTR\nクリック率", "Source_CTR")),
        "Source_CPC": _number(_pick(row, header, "CPC\nクリック単価", "Source_CPC")),
        "Source_Engagement_Rate": _number(_pick(row, header, "Engagement rate\nアクション率", "Source_Engagement_Rate")),
        "Source_CPE": _number(_pick(row, header, "CPE\nアクション単価", "Source_CPE")),
        "Source_EC_Effect_Cost": _number(_pick(row, header, "EC効果単価", "Source_EC_Effect_Cost")),
        "Source_EC_Cart_Purchase_Cost": _number(_pick(row, header, "EC効果単価（ショッピングカード＋購買）", "Source_EC_Cart_Purchase_Cost")),
        "Source_EC_ROI": _number(_pick(row, header, "EC ROI", "Source_EC_ROI")),
        "Store_Visit_Rate": _number(_pick(row, header, "入店率", "Store_Visit_Rate")),
        "Store_Purchase_Rate": _number(_pick(row, header, "買上げ率", "Store_Purchase_Rate")),
        "Period_Revenue_Share": _number(_pick(row, header, "期間売上の比率", "Period_Revenue_Share")),
        "Source_ROI": _number(_pick(row, header, "ROI", "Source_ROI")),
        "Post_URL": str(_pick(row, header, "link", "Post_URL", "投稿链接", "IG贴文链接") or "").strip(),
        "Source_Errors": ", ".join(str(header[i]).replace("\n", " ").strip() for i, value in enumerate(row)
                                      if isinstance(value, str) and value.strip().startswith(("#REF!", "#VALUE!", "#N/A", "#DIV/0!"))),
        "Source_File": filename, "Source_Sheet": sheet, "Source_Row": row_number,
    }
    return record


def _parse_koc_sheet(raw: pd.DataFrame, agency: str, filename: str, sheet: str) -> list[dict[str, Any]]:
    rows = raw.where(pd.notna(raw), None).values.tolist()
    records: list[dict[str, Any]] = []
    delivery = _delivery(sheet)
    for i, row in enumerate(rows):
        line = " ".join(str(x) for x in row[:4] if x is not None).lower()
        if "koc ad boost" in line or "koc id boost" in line or "koc boost" in line:
            delivery = "Boost"
        elif "koc performance" in line:
            delivery = "Organic"
        if not _header_type(row):
            continue
        header = row
        section_delivery = delivery
        for j in range(i + 1, len(rows)):
            candidate = rows[j]
            name = str(_pick(candidate, header, "KOC", "KOC名称", "KOC_Name") or "").strip()
            if not name:
                # Empty spacer rows can occur inside a section; the next real
                # header or section title stops parsing instead.
                continue
            if _header_type(candidate) or _norm(name) in {"合計", "合计", "total"} or "達成率" in name or "达成率" in name:
                break
            record = _row_to_detail(candidate, header, agency, section_delivery, filename, sheet, j + 1)
            if record["KOC"] and (pd.notna(record["Impressions"]) or pd.notna(record["Engagement"]) or pd.notna(record["Fee_Gross_HKD"])):
                records.append(record)
    return records


def _parse_targets(raw: pd.DataFrame, agency: str) -> list[dict[str, Any]]:
    rows = raw.where(pd.notna(raw), None).values.tolist()
    result = []
    for i, row in enumerate(rows):
        label = _norm(row[0] if row else "")
        if label not in {"organic", "boosting", "boost"}:
            continue
        delivery = "Boost" if label.startswith("boost") else "Organic"
        kpi = next((rows[j] for j in range(i + 1, min(i + 4, len(rows))) if _norm(rows[j][0]) == "kpi"), None)
        if kpi is None:
            continue
        metrics = BOOST_METRICS if delivery == "Boost" else ORGANIC_METRICS
        target = {"Agency": agency, "Delivery_Type": delivery, "Planned_KOC_Count": np.nan, **{m: np.nan for m in METRICS}}
        for m, value in zip(metrics, kpi[1:]):
            target[m] = _number(value)
        result.append(target)
    return result


def _parse_campaign_targets(raw: pd.DataFrame, agency: str) -> list[dict[str, Any]]:
    """Read Organic/Boost KPI rows in the Q4 Christmas advertising section."""
    rows = raw.where(pd.notna(raw), None).values.tolist()
    header = None
    result = []
    for row in rows:
        names = {_norm(x) for x in row}
        if "項目" in names and "費用ac費別" in names:
            header = row
            continue
        if header is None:
            continue
        item = str(_pick(row, header, "項目", "项目") or "").strip()
        if not item or "KOC" not in item.upper() or "名" not in item:
            continue
        count_match = re.search(r"(\d+)\s*名", item)
        if count_match is None:
            continue
        delivery = _delivery(item)
        target = {"Agency": agency, "Delivery_Type": delivery, "Planned_KOC_Count": float(count_match.group(1)), **{m: np.nan for m in METRICS}}
        target.update({
            "Posts": float(count_match.group(1)),
            "Amount": _number(_pick(row, header, "費用（AC費別）", "费用（AC费别）")),
            "Impressions": _number(_pick(row, header, "IMP\n表示回数", "Views\n閲覧数")),
            "Clicks": _number(_pick(row, header, "Clicks\nクリック回数")),
            "Engagement": _number(_pick(row, header, "Engagement\nアクション数")),
            "CPM": _number(_pick(row, header, "CPM\n千回単価")),
            "CPC": _number(_pick(row, header, "CPC\nクリック単価")),
            "CPE": _number(_pick(row, header, "CPE\nアクション単価")),
            "Product_Views": _number(_pick(row, header, "Product View\n商品閲覧")),
            "Add_to_Cart": _number(_pick(row, header, "Add to Cart\nショッピングカート")),
            "Purchases": _number(_pick(row, header, "Purchase\n購買")),
            "EC_Effect": _number(_pick(row, header, "EC効果")),
            "EC_Effect_Cost": _number(_pick(row, header, "EC効果単価")),
        })
        result.append(target)
    return result


def read_agency_workbook(payload: bytes, agency: str, filename: str) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Read an agency workbook with Q4 sections or the standard input sheets."""
    xls = pd.ExcelFile(BytesIO(payload))
    detail_rows: list[dict[str, Any]] = []
    targets: list[dict[str, Any]] = []
    explicit_targets: list[dict[str, Any]] = []
    audit: list[dict[str, Any]] = []
    q4_christmas = [s for s in xls.sheet_names if "q4" in s.lower() and ("圣诞" in s or "聖誕" in s) and ("广告效果" in s or "広告效果" in s)]
    detail_sheets = set(q4_christmas) if q4_christmas else set(xls.sheet_names)
    for sheet in xls.sheet_names:
        if sheet in {"Organic_Detail", "Boost_Detail", "KOC_Detail"}:
            frame = pd.read_excel(xls, sheet_name=sheet)
            frame.columns = [str(c).strip() for c in frame.columns]
            for i, values in enumerate(frame.values.tolist(), 2):
                header = frame.columns.tolist()
                row_delivery = _delivery(sheet, "Organic")
                if "Delivery_Type" in frame.columns:
                    row_delivery = _delivery(values[frame.columns.get_loc("Delivery_Type")], row_delivery)
                detail_rows.append(_row_to_detail(values, header, agency, row_delivery, filename, sheet, i))
        elif sheet == "KPI_Targets":
            frame = pd.read_excel(xls, sheet_name=sheet)
            for _, source in frame.iterrows():
                delivery = _delivery(source.get("Delivery_Type", "Organic"))
                target = {"Agency": agency, "Delivery_Type": delivery}
                target.update({m: _number(source.get(m)) for m in ["Planned_KOC_Count", *METRICS]})
                explicit_targets.append(target)
        else:
            raw = pd.read_excel(xls, sheet_name=sheet, header=None, keep_default_na=False)
            if sheet in detail_sheets:
                detail_rows.extend(_parse_koc_sheet(raw, agency, filename, sheet))
                targets.extend(_parse_campaign_targets(raw, agency))
            if sheet.strip().lower() == "q4":
                explicit_targets.extend(_parse_targets(raw, agency))
        audit.append({"Agency": agency, "File": filename, "Sheet": sheet})
    detail = pd.DataFrame(detail_rows, columns=DETAIL_COLUMNS)
    if not detail.empty:
        detail = detail[detail["KOC"].astype(str).str.strip().ne("")].copy()
        # pandas turns Excel error cells into NaN. Read those cells with
        # openpyxl so the original #REF! locations remain visible in audit.
        wb = load_workbook(BytesIO(payload), read_only=True, data_only=True)
        for sheet in detail["Source_Sheet"].dropna().unique():
            if sheet not in wb:
                continue
            source_rows = detail.loc[detail["Source_Sheet"].eq(sheet), "Source_Row"].dropna().astype(int)
            if source_rows.empty:
                continue
            error_rows = {}
            for row in wb[sheet].iter_rows(min_row=int(source_rows.min()), max_row=int(source_rows.max())):
                errors = [f"{get_column_letter(cell.column)}:{cell.value}" for cell in row
                          if isinstance(cell.value, str) and cell.value.strip().startswith(("#REF!", "#VALUE!", "#N/A", "#DIV/0!"))]
                if errors:
                    error_rows[row[0].row] = ", ".join(errors)
            mask = detail["Source_Sheet"].eq(sheet)
            detail.loc[mask, "Source_Errors"] = detail.loc[mask, "Source_Row"].map(error_rows).fillna(detail.loc[mask, "Source_Errors"])
        wb.close()
    merged_targets: dict[tuple[str, str], dict[str, Any]] = {}
    for row in targets + explicit_targets:
        key = (row["Agency"], row["Delivery_Type"])
        current = merged_targets.setdefault(key, {"Agency": key[0], "Delivery_Type": key[1], **{c: np.nan for c in TARGET_COLUMNS[2:]}})
        for column in TARGET_COLUMNS[2:]:
            if pd.notna(row.get(column)):
                current[column] = row[column]
    target_frame = pd.DataFrame(merged_targets.values(), columns=TARGET_COLUMNS)
    return detail, target_frame, pd.DataFrame(audit)


def normalize_detail(frame: pd.DataFrame) -> pd.DataFrame:
    out = frame.copy()
    for col in DETAIL_COLUMNS:
        if col not in out:
            out[col] = True if col == "Included" else np.nan if col in NUMERIC_DETAIL or col == "Source_Row" else ""
    out = out[DETAIL_COLUMNS]
    for col in NUMERIC_DETAIL:
        out[col] = out[col].map(_number)
    out["Included"] = out["Included"].map(lambda x: False if str(x).strip().lower() in {"false", "0", "no", "否", ""} else True)
    for col in ["Agency", "Delivery_Type", "Boost_Basis", "KOC", "Post_URL", "Source_Errors", "Source_File", "Source_Sheet"]:
        out[col] = out[col].fillna("").astype(str).str.strip()
    out["Delivery_Type"] = out["Delivery_Type"].map(lambda x: _delivery(x))
    out = out[out["Agency"].ne("") & out["KOC"].ne("")].copy()
    return out.reset_index(drop=True)


def normalize_targets(frame: pd.DataFrame) -> pd.DataFrame:
    out = frame.copy()
    for col in TARGET_COLUMNS:
        if col not in out:
            out[col] = np.nan if col in METRICS or col == "Planned_KOC_Count" else ""
    out = out[TARGET_COLUMNS]
    for col in ["Planned_KOC_Count", *METRICS]:
        out[col] = out[col].map(_number)
    out["Agency"] = out["Agency"].fillna("").astype(str).str.strip()
    out["Delivery_Type"] = out["Delivery_Type"].map(lambda x: _delivery(x))
    return out[out["Agency"].ne("")].drop_duplicates(["Agency", "Delivery_Type"], keep="last").reset_index(drop=True)


def _sum_or_nan(values: pd.Series) -> float:
    return float(values.sum()) if values.notna().any() else np.nan


def _rate(numerator: float, denominator: float, scale: float = 1.0) -> float:
    return numerator / denominator * scale if pd.notna(numerator) and pd.notna(denominator) and denominator > 0 else np.nan


def actuals(detail: pd.DataFrame) -> dict[str, float]:
    if detail.empty:
        return {m: np.nan for m in METRICS}
    fallback = detail["Agency"] + "|" + detail["KOC"] + "|" + detail.index.astype(str)
    urls = detail["Post_URL"].where(detail["Post_URL"].ne(""), fallback)
    ec_components = detail[["Product_Views", "Add_to_Cart", "Purchases"]]
    derived_ec = ec_components.fillna(0).sum(axis=1).where(ec_components.notna().any(axis=1))
    ec_effect_rows = detail["EC_Effect"].combine_first(derived_ec)
    values = {
        "Posts": float(urls.nunique()),
        "Amount": _sum_or_nan(detail["Fee_Excl_AC_HKD"]),
        "Impressions": _sum_or_nan(detail["Impressions"]),
        "Clicks": _sum_or_nan(detail["Clicks"]),
        "Engagement": _sum_or_nan(detail["Engagement"]),
        "Product_Views": _sum_or_nan(detail["Product_Views"]),
        "Add_to_Cart": _sum_or_nan(detail["Add_to_Cart"]),
        "Purchases": _sum_or_nan(detail["Purchases"]),
        "EC_Effect": _sum_or_nan(ec_effect_rows),
    }
    values["CPM"] = _rate(values["Amount"], values["Impressions"], 1000)
    values["CPC"] = _rate(values["Amount"], values["Clicks"])
    values["CPE"] = _rate(values["Amount"], values["Engagement"])
    values["EC_Effect_Cost"] = _rate(values["Amount"], values["EC_Effect"])
    return values


def _aggregate_targets(targets: pd.DataFrame) -> dict[str, float]:
    # A partial set of agency targets is not a three-agency target.
    out = {m: float(targets[m].sum()) if not targets.empty and targets[m].notna().all() else np.nan for m in METRICS}
    # Combined rate targets are recalculated from combined target spend and
    # volume, not averaged across agencies with different headcounts.
    out["CPM"] = _rate(out["Amount"], out["Impressions"], 1000)
    out["CPC"] = _rate(out["Amount"], out["Clicks"])
    out["CPE"] = _rate(out["Amount"], out["Engagement"])
    out["EC_Effect_Cost"] = _rate(out["Amount"], out["EC_Effect"])
    return out


def scorecard(detail: pd.DataFrame, targets: pd.DataFrame, delivery: str, agency: str | None = None) -> pd.DataFrame:
    scope = detail[detail["Delivery_Type"].eq(delivery)]
    target_scope = targets[targets["Delivery_Type"].eq(delivery)]
    if agency is not None:
        scope = scope[scope["Agency"].eq(agency)]
        target_scope = target_scope[target_scope["Agency"].eq(agency)]
    actual = actuals(scope)
    if agency is None:
        target = _aggregate_targets(target_scope)
    elif target_scope.empty:
        target = {m: np.nan for m in METRICS}
    else:
        target = {m: _number(target_scope.iloc[-1][m]) for m in METRICS}
    metrics = BOOST_METRICS if delivery == "Boost" else ORGANIC_METRICS
    rows = []
    for label, source in [("KPI", target), ("実績", actual)]:
        rows.append({"项目": label, **{LABELS[m]: source[m] for m in metrics}})
    attainment = {}
    for m in metrics:
        a, t = actual[m], target[m]
        attainment[LABELS[m]] = _rate(t, a) if m in LOWER_BETTER else _rate(a, t)
    rows.append({"项目": "達成", **attainment})
    return pd.DataFrame(rows)


def quality_checks(detail: pd.DataFrame, targets: pd.DataFrame, expected_agencies: list[str]) -> pd.DataFrame:
    issues = []
    for agency in expected_agencies:
        for delivery in ("Organic", "Boost"):
            subset = detail[detail["Agency"].eq(agency) & detail["Delivery_Type"].eq(delivery)]
            target = targets[targets["Agency"].eq(agency) & targets["Delivery_Type"].eq(delivery)]
            if subset.empty:
                issues.append((agency, delivery, "尚无明细数据"))
            if target.empty or target["Posts"].isna().all():
                issues.append((agency, delivery, "尚未填写 KPI 目标"))
    if not detail.empty:
        missing_basis = int((detail["Delivery_Type"].eq("Boost") & detail["Boost_Basis"].eq("")).sum())
        if missing_basis:
            issues.append(("全部", "Boost口径", f"{missing_basis} 条 Boost 明细未注明增量或累计；跨 Organic/Boost 合计需人工确认"))
        source_errors = int(detail["Source_Errors"].ne("").sum())
        if source_errors:
            issues.append(("全部", "原始公式", f"{source_errors} 条明细存在 #REF! 等原表公式错误，相关字段未参与计算"))
        for col in ("Fee_Excl_AC_HKD", "Impressions", "Engagement"):
            missing = int(detail[col].isna().sum())
            if missing:
                issues.append(("全部", col, f"{missing} 条明细缺少 {col}"))
            invalid = int((detail[col] < 0).fillna(False).sum())
            if invalid:
                issues.append(("全部", col, f"{invalid} 条明细为负数"))
        links = detail[detail["Post_URL"].ne("")]
        duplicates = int(links.duplicated(["Agency", "Delivery_Type", "Post_URL"]).sum())
        if duplicates:
            issues.append(("全部", "Post_URL", f"{duplicates} 条同机构同类型链接重复"))
    return pd.DataFrame(issues, columns=["机构", "范围", "检查结果"])


def report_bytes(detail: pd.DataFrame, targets: pd.DataFrame, agencies: list[str], full_detail: pd.DataFrame | None = None) -> bytes:
    targets = normalize_targets(targets)
    missing = [{"Agency": agency, "Delivery_Type": delivery, "Planned_KOC_Count": np.nan, **{m: np.nan for m in METRICS}}
               for agency in agencies for delivery in ("Organic", "Boost")
               if not ((targets["Agency"] == agency) & (targets["Delivery_Type"] == delivery)).any()]
    if missing:
        targets = pd.concat([targets, pd.DataFrame(missing, columns=TARGET_COLUMNS)], ignore_index=True)
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        scorecard(detail, targets, "Organic").to_excel(writer, sheet_name="三家汇总_Organic", index=False)
        scorecard(detail, targets, "Boost").to_excel(writer, sheet_name="三家汇总_Boosting", index=False)
        for i, agency in enumerate(agencies[:3], 1):
            organic = scorecard(detail, targets, "Organic", agency)
            boost = scorecard(detail, targets, "Boost", agency)
            organic.insert(0, "机构", agency)
            boost.insert(0, "机构", agency)
            organic.to_excel(writer, sheet_name=f"机构{i}_Organic", index=False)
            boost.to_excel(writer, sheet_name=f"机构{i}_Boosting", index=False)
        (detail if full_detail is None else full_detail).to_excel(writer, sheet_name="三家机构全量明细", index=False)
        targets.to_excel(writer, sheet_name="机构KPI目标", index=False)
        quality_checks(detail, targets, agencies).to_excel(writer, sheet_name="数据检查", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.sheet_view.showGridLines = False
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = __import__("openpyxl").styles.Font(bold=True, color="FFFFFF")
                cell.fill = __import__("openpyxl").styles.PatternFill("solid", fgColor="173D2D")
            for col in ws.columns:
                letter = col[0].column_letter
                ws.column_dimensions[letter].width = min(28, max(12, max(len(str(c.value or "")) for c in list(col)[:30]) + 2))
            if "Organic" in ws.title or "Boosting" in ws.title:
                label_col = 2 if ws.title.startswith("机构") else 1
                for cell in ws[4][label_col:]:
                    cell.number_format = "0.0%"
    return out.getvalue()


def input_template_bytes() -> bytes:
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        pd.DataFrame(columns=DETAIL_COLUMNS).to_excel(writer, sheet_name="Organic_Detail", index=False)
        pd.DataFrame(columns=DETAIL_COLUMNS).to_excel(writer, sheet_name="Boost_Detail", index=False)
        pd.DataFrame(columns=TARGET_COLUMNS).to_excel(writer, sheet_name="KPI_Targets", index=False)
    return out.getvalue()


def working_copy_bytes(full_detail: pd.DataFrame, targets: pd.DataFrame, agencies: list[str]) -> bytes:
    """Save editable inputs for continuation on another computer."""
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        normalize_detail(full_detail).to_excel(writer, sheet_name="Working_Detail", index=False)
        normalize_targets(targets).to_excel(writer, sheet_name="KPI_Targets", index=False)
        pd.DataFrame({"Agency": agencies}).to_excel(writer, sheet_name="Agency_Order", index=False)
        pd.DataFrame({"说明": ["在另一台电脑打开看板，上传此文件到「恢复工作副本」。",
                                 "工作副本保留所有明细、KPI目标和 Included 勾选状态。",
                                 "每次在网页修改后，请重新下载工作副本；网页会话不是永久数据库。"]}).to_excel(writer, sheet_name="使用说明", index=False)
    return out.getvalue()


def read_working_copy(payload: bytes) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Restore a working copy or a previously downloaded report."""
    xls = pd.ExcelFile(BytesIO(payload))
    detail_sheet = "Working_Detail" if "Working_Detail" in xls.sheet_names else "三家机构全量明细"
    target_sheet = "KPI_Targets" if "KPI_Targets" in xls.sheet_names else "机构KPI目标"
    if detail_sheet not in xls.sheet_names or target_sheet not in xls.sheet_names:
        raise ValueError("文件缺少工作明细或 KPI 目标表。请上传本看板导出的工作副本或 Excel 报告。")
    detail = normalize_detail(pd.read_excel(xls, sheet_name=detail_sheet))
    targets = normalize_targets(pd.read_excel(xls, sheet_name=target_sheet))
    if "Agency_Order" in xls.sheet_names:
        order = pd.read_excel(xls, sheet_name="Agency_Order")
        agencies = [str(x).strip() for x in order.get("Agency", pd.Series(dtype=str)).dropna() if str(x).strip()]
    else:
        agencies = list(dict.fromkeys(targets["Agency"].tolist()))
    if len(agencies) != 3 or len(set(agencies)) != 3:
        raise ValueError("工作副本必须包含三个不同的机构名称。")
    return detail, targets, agencies
