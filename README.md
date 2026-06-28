# AI 开发者调查可视化分析

## 项目功能简介
本项目基于 2025 Stack Overflow Developer Survey，分析职业开发者对 AI 工具、AI Agent、信任程度和职业影响的态度，并制作成图表和网页展示。

线上网页：<https://1844278557.github.io/ai-developer-survey-visualization/>

## 技术架构
- `index.html`：GitHub Pages 展示首页，由本地 `最终网页展示.html` 发布而来。
- `notebooks/Preprocess_中文可视化版.ipynb`：数据清洗、指标整理和图表生成流程。
- `figures/`：静态可视化图表。
- `interactive/`：交互式 HTML 图表。
- `data/survey_results_schema.csv`：问卷字段说明。
- `docs/2025_Developer_Survey_Tool.pdf`：调查问卷工具说明。
- `scripts/build_final_report_docx.py`：本地生成 Word 报告的脚本。

说明：原始数据 `survey_results_public.csv` 约 140MB，未上传到 GitHub；Word 最终报告按要求不放入仓库。

## 本地运行方法
直接用浏览器打开 `index.html` 即可查看网页成果。若需要重新生成图表，需要先从 Stack Overflow 官方数据源获取 2025 开发者调查原始数据。

## 部署方法和命令
网页已部署到 GitHub Pages：
<https://1844278557.github.io/ai-developer-survey-visualization/>

## 测试方法和常用命令
- 检查网页：打开线上链接或本地 `index.html`。
- 检查图表：查看 `figures/` 和 `interactive/`。

## 搜索记录
本次是在已有项目成果基础上整理报告和发布网页，没有重新访问 skills.sh 或 GitHub 搜索参考方案。

## 已完成功能列表
- 数据清洗与字段整理。
- 静态图表生成。
- 交互式 HTML 图表生成。
- 长网页成果展示。
- GitHub Pages 线上发布。

## 待办事项
- 如需完全复现，请下载官方原始调查数据并放回项目根目录。