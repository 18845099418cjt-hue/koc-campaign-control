# Q4 KOC 三家机构效果看板

Streamlit 单页看板，按三家机构分别导入 Excel，输出 Organic 和 Boosting 的 KPI／実績／達成总表、机构对比、全量 KOC 明细和 Excel 报告。

## 导入

- 左侧为三家机构各自的名称和 Excel 上传框。
- 支持现有 Q4 圣诞工作簿中 `KOC Performance`、`KOC Ad Boost` 两段明细，以及 `Q4` 工作表中的 Organic／Boosting KPI 目标。
- 也可下载标准输入模板，分别填写 `Organic_Detail`、`Boost_Detail`、`KPI_Targets`。
- 页面上的明细和 KPI 目标可直接编辑。编辑仅保留在当前浏览器会话；请下载报告保存结果。
- `纳入统计` 勾选框控制本期実績范围。取消勾选的行保留在全量明细，但不参与汇总。
- Boost 明细建议填写 `Boost_Basis`（增量或累计）；口径未注明会出现在数据检查中。两类直接相加的数字会明确标注为未去重合计。

## 费用与达成口径

- 明细保留 `費用`（含 AC）和 `費用（AC費別）`（不含 AC）。
- 汇总表中的「金額」、CPM、CPC、CPE、EC効果単価按不含 AC 费用计算。
- 投稿数按投稿链接去重；缺少链接时按明细行计数。
- 曝光、点击、互动、Product view、Add to Cart、Purchase、EC效果按有效明细求和。
- 达成率：数量和金额为実績 ÷ KPI；CPM、CPC、CPE、EC効果単価为 KPI ÷ 実績。
- 三家整体 KPI 对数量、金额分别求和；比率从汇总金额和汇总效果重新计算，不平均三家机构的百分比。
- 缺失数据保持空白，不把 `-` 或 `#REF!` 当成 0。
- 原始表的 `#REF!` 会记录在全量明细的 `Source_Errors` 列，并出现在数据检查中。

## 报告

点击「下载 Excel 报告」会得到：三家整体 Organic、三家整体 Boosting、每家机构两张 KPI 表、全量明细、机构 KPI 目标、数据检查，共 11 张工作表。

目前只有一份历史参考工作簿，里面的 `Q4` 统计快照为 Organic 37、Boosting 9，而 `Q4圣诞广告效果` 的逐条明细为 Organic 50、Boosting 20。程序会按当前勾选的明细重算実績；三家正式汇总需导入同周期的三家机构文件。

## 本地运行

```bash
python3 -m pip install -r requirements.txt
streamlit run app.py
```
