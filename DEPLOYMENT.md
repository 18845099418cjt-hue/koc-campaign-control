# 云端部署说明

## 推荐顺序

1. 先用 Streamlit Community Cloud 做内部演示。
2. 需要团队长期使用时，使用 Render、Railway 或公司云服务器。
3. 需要历史数据长期保存时，接 PostgreSQL 或 Supabase，不要依赖本地 `history/` 目录。

## Streamlit Community Cloud

把以下文件放入 GitHub 仓库：

```text
app.py
data_engine.py
requirements.txt
.streamlit/config.toml
README.md
```

在 Streamlit Cloud 选择仓库和 `app.py` 作为入口即可。云端没有桌面基线文件，因此页面会自动进入“上传三家机构文件”模式。

## Render

项目已经提供 `render.yaml`。部署时选择这个仓库，Render 会读取配置并执行：

```bash
pip install -r requirements.txt
streamlit run app.py --server.address=0.0.0.0 --server.port=$PORT
```

## Docker

```bash
docker build -t koc-campaign-control .
docker run -p 8501:8501 koc-campaign-control
```

## 生产环境注意事项

- 机构费用和 KOC 数据属于内部数据，正式部署应加登录和访问控制。
- `history/` 只适合本机演示。云端重启或重新部署后，本地文件可能丢失。
- 正式版建议把历史快照存入 PostgreSQL / Supabase，并把原始 Excel 存入对象存储。
- 当前系统不会自动把本机桌面文件上传到云端。每周需要在页面上传三家机构文件，或通过云端存储接入。
- Boost 数据必须标记“累计”或“增量”，口径不明的记录应先人工确认。
