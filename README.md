# KOC数据统计自动化系统

这是一个面向香港三家 KOC 合作机构的 Python + Streamlit 自动化模板和 Dashboard。

## 主要功能

- 同时导入三家机构的 Excel
- 统一广告项目和 KOC 明细字段
- 区分自然投稿与 Boost 投流
- 支持每家机构不同的 KOC 人数和 KPI 目标
- 计算 KOC、机构和整体的费用、曝光、互动、CPM、CPE 和 KPI 达成率
- 会员投稿链接保留在 KOC 明细，不进入管理层汇总
- 自动生成异常清单，保留人工确认状态
- 保存每周历史快照并支持趋势比较
- 输出机构汇总、KOC汇总、Organic / Boost 明细和异常检查 Excel

## 标准模板工作表

- `Agency_Config`：三家机构名称、KOC人数、Organic / Boost / Total KPI目标
- `Agency_Ad_Import`：广告项目及平台效果数据
- `Agency_KOC_Import`：每位 KOC 的自然投稿和 Boost 明细
- `KPI_Rules`：更细的机构、周期、指标和高低判断规则
- `Metric_Dictionary`：字段与口径说明
- `README`：填写流程

一条 KOC 投稿如果同时有自然和 Boost，可以用两行表示：同一 `Post_URL`，分别填写 `Delivery_Type=自然投稿` 和 `Delivery_Type=Boost`。Boost 必须填写 `Boost_Basis`，说明是“累计”还是“增量”。

## 运行

```bash
cd "/Users/tongtong/Desktop/KOC数据自动化看板"
python3 -m pip install -r requirements.txt
streamlit run app.py
```

打开终端显示的本地地址即可使用。

## 每周流程

1. 机构按各自原始格式提交 Excel，或直接填写标准模板。
2. 在 Dashboard 上传三家机构文件并填写机构名称。
3. 在机构配置中补充三家机构人数和 KPI 目标。
4. 先查看“数据检查”，确认重复、缺失和 Boost 口径。
5. 查看机构对比、KOC排名和 Organic vs Boost。
6. 下载 Q4 效果报告并保存本周期历史快照。

## 口径规则

- CPM = 费用 ÷ 曝光 × 1000。
- CPC = 费用 ÷ 点击。
- CTR = 点击 ÷ 曝光。
- CPE = 费用 ÷ 互动。
- ROI = 相关销售 ÷ 费用。
- 费用默认使用 `Cost_Incl_AC_HKD`。如果需要排除 AC，可在侧边栏切换到 `AC费别`。
- Boost 必须填写累计或增量口径，口径不明的数据进入异常清单。

## 当前文件的分析边界

整体 KPI 达成率按汇总实际值和汇总目标值计算，不取三家机构达成率的简单平均。低值更好的指标（例如 CPE、CPM）使用“目标值 ÷ 实际值”计算达成率。

当前提供的参考工作簿会以“内部基线”模式展示广告项目结构。正式机构排名需要三家机构同周期数据和各自 KPI 目标。
