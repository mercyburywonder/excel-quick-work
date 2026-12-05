---
name: excel-data-workbench
description: 用本地 DataForge 工作台处理 Excel/CSV 数据：导入体检、清洗、透视、多表模型/SQLite、21 类统计、7 类优化与蒙特卡洛、图表和 Excel 报告；支持连接器/字段契约/质量规则/定时任务、指标语义层/场景版本/权限审计脱敏、行业报表模板、整文件夹递归导入、自动关系推断、PDF/Word/PPT/Markdown 文档理解与可选 AI 问答；内置 11 个多行业样例，并维护原生 .xlsm 模板。当用户要求清洗表格、做数据透视、批量处理、统计分析、求最优解、读取文档或生成 Excel 报告时使用。
---

# Excel Data Workbench

## 何时使用

- 用户给来 CSV/XLSX，要求体检、清洗、透视、统计、优化、图表或导出 Excel 报告。
- 需要把多张表按关系连接，做 SQLite 查询或多表统计。
- 需要交付带 Power Query / 数据模型 / 透视 / VBA 的 `.xlsm` 模板。
- 需要重复跑一套分析流程，或给非技术用户一个可点击的本地界面。

项目根目录：克隆后的仓库根目录（下称 `ROOT`；Windows 可设为 `%DATAFORGE_ROOT%`）。下文命令都从 `ROOT` 执行。

## 启动

优先双击桌面版（不需要 Python）：

```text
dist\DataForge\DataForge.exe
```

或解压 `dist\DataForge-portable.zip` 后运行。桌面版会启动本地服务并打开原生窗口；工作区在 `%LOCALAPPDATA%\DataForge`，顶部「Excel 模板」按钮用 Microsoft Excel 打开内置 `.xlsm`。

开发/脚本模式：

```bat
cd /d <克隆目录>
start_workbench.bat
```

或：

```bat
python start_workbench.py
```

访问 <http://127.0.0.1:5000>。健康检查：

```powershell
Invoke-WebRequest -UseBasicParsing http://127.0.0.1:5000/api/health
```

> 本机若配置了 HTTP 代理，Python requests 可能把 127.0.0.1 也走代理；脚本里用 `Session(); s.trust_env=False`。

## 推荐工作流

1. **导入**：`POST /api/upload`（multipart `file`，可选 `sheet`）、`POST /api/sample {"file":"business_sales_dirty.csv"}`，或多表包 `POST /api/sample/pack {"pack":"retail"}`。
2. **体检**：响应里的 `profile`；必要时 `POST /api/profile {"dataset_id":...}`。
3. **清洗**：`POST /api/clean/auto {"dataset_id":...}` 拿配置；确认后 `POST /api/clean {"dataset_id":...,"config":...}`，得到新 `dataset.id`。
4. **透视**：`POST /api/pivot`，参数 `dataset_id/rows/cols/values/aggfunc`。
5. **统计**：`GET /api/stats/methods` 看目录；`POST /api/stats {"dataset_id","method","params"}`。
6. **优化**：`GET /api/optimize/models`；`POST /api/optimize {"model","params"}`。
7. **多表模型**：`POST /api/model/upload`（多文件 `files`）→ `POST /api/model/join`（`tables`、`relationships`）→ `POST /api/model/sql`；也可 `POST /api/model/auto` 自动推断关系并连接。
8. **整文件夹**：`POST /api/folder/scan {"path":"D:\\项目\\数据"}` 或 `POST /api/folder/import`（`files` + `paths`）；返回 `tables/docs/relationships/base/errors`，随后调用 `/api/model/auto`。
9. **工作路径**：`GET/POST /api/settings {"work_path":"..."}` 保存；`POST /api/settings/browse` 打开本机目录选择器。
10. **文档**：`POST /api/doc/upload`（`files`）→ `GET /api/docs` → `GET /api/doc/<id>` → `POST /api/doc/ask {"doc_id","question"}`；`GET /api/ai/status` 查看本地/AI 模式。
11. **导出**：`POST /api/export`，下载 `download_url`。
12. 报告输出在 `ROOT/workspace/exports/`，数据集缓存 `ROOT/workspace/datasets/`，文档在 `ROOT/workspace/docs/`。

所有写操作返回 `{ok:true,...}`；失败返回 `{ok:false,error:"..."}` 与 4xx/5xx。

## 行业样例库

`POST /api/sample {"file":"..."}` 加载单表；`POST /api/sample/pack {"pack":"retail"}` 加载六组多表包（事实+维表、自动关系、SQLite）。UI 导入页右侧两列卡片，多表卡会自动跳到模型页。完整字段、口径和关系见 `samples/README.md`。

| 样例 | 行数 | 主要用途 |
|---|---:|---|
| `business_sales.csv` / `business_sales_dirty.csv` | 360 / 317 | 商业销售、清洗教学 |
| `medical_clinical.csv` | 220 | 临床试验/组间比较 |
| `internet_funnel.csv` | 500 | 渠道漏斗/转化 |
| `retail_sales.csv` + `retail_stores.csv` + `retail_products.csv` | 720 + 8 + 12 | 零售多表模型（关系 `store_id`/`product_id`） |
| `retail_sales_dirty.csv` | 280 | 零售脏数据清洗 |
| `healthcare_encounters.csv` + `healthcare_departments.csv` | 640 + 7 | 医院运营（`department_id`） |
| `saas_subscriptions.csv` + `saas_plans.csv` | 916 + 5 | SaaS MRR/流失（`plan_id`） |
| `manufacturing_batches.csv` + 产线/操作员维表 | 560 + 5 + 12 | 制造质量（`line_id`/`operator_id`） |
| `finance_transactions.csv` + `finance_accounts.csv` | 900 + 10 | 财务预算/科目（`account_id`） |
| `marketing_daily.csv` + `marketing_campaigns.csv` | 365 + 12 | 营销 ROI（`campaign_id`） |

重新生成：`python samples\generate_industry_pack.py`（seed 20251201，全部合成数据）。生成新行业包时使用 `skills/industry-dataset-generator/SKILL.md`。

## P0 数据底座

P0 是“连接器 → 字段契约 → 质量规则 → 定时任务 → 报表模板”的流水线，页面在左侧「数据底座」。

```text
GET  /api/p0/catalog                   # 类型、模板、规则目录
GET/POST /api/connections              # 保存连接
POST /api/connection/test|run          # 测试/读取
GET/POST /api/mappings                 # 字段契约
POST /api/mapping/infer|match|preview|apply
GET/POST /api/qualities                # 质量规则集
POST /api/quality/suggest|run
GET/POST /api/jobs                     # 定时任务
POST /api/job/<id>/toggle|run
GET  /api/job/runs
GET  /api/report/templates
POST /api/report/build                 # {"dataset_id","template_id"}
```

连接配置示例：

```json
{"name":"销售 CSV","type":"csv","config":{"path":"D:\\data\\sales.csv","header_row":1,"limit":0}}
{"name":"本地库","type":"sqlite","config":{"path":"D:\\data\\biz.db","query":"SELECT * FROM sales"}}
{"name":"接口","type":"api","config":{"url":"https://example.com/api/orders","records_path":"data.items","timeout":20}}
```

任务执行链：`run_connection` → 可选 `apply_mapping` → `save_dataset` → 可选 `run_quality`；质量 high 问题将状态置 `blocked`，异常置 `failed`，每次运行写 `workspace/job_runs.json`。调度器在首次请求后启动，每 5 秒检查，最小间隔 60 秒。

报表模板：`sales`、`medical`、`internet`、`finance`；生成的文件在 `workspace/exports/`，返回 `download_url`。字段不足时自动降级为通用摘要，不报错。

## P1 语义层与治理

页面在左侧「语义层」，四个 tab：指标词典、场景版本、治理与审计、Excel 任务窗格。

```text
GET  /api/p1/catalog                  # 指标/公式/场景/安全目录
GET/POST /api/metrics                 # 指标定义
POST /api/metrics/evaluate            # {"dataset_id","metric_ids"?}
GET/POST /api/scenarios               # 场景快照
POST /api/scenario/<id>/compare|restore|lock
GET/POST /api/security                # 角色/水印
POST /api/security/scan|mask          # PII 扫描/脱敏
GET  /api/security/audit              # 审计日志
```

- 指标公式只允许列名、数字、统计函数白名单；`owner`/`analyst`/`viewer` 中 viewer 的写操作返回 403。
- 场景快照含 fingerprint、schema、缺失/重复与数值统计；锁定后不可删除；对比返回行数/列变化与数值 diff。
- PII 扫描覆盖姓名、电话、邮箱、身份证、银行卡、地址；数字型电话/证件也识别，返回脱敏样例。
- 导出报告页脚自动写 `security.watermark()`；报告写入 `workspace/exports/`。

Excel 任务窗格：桌面版自动在 `https://localhost:5443` 启动 HTTPS；源码版运行 `python desktop/addin_server.py`，再在 Excel「插入 → 加载项 → 我的加载项 → 上传」选择 `app/static/addin/manifest.xml`。任务窗格可读取数据集、计算指标并插入摘要。

## 关键参数

### 清洗 config

```json
{
  "normalize_headers": true,
  "trim_text": true,
  "empty_to_nan": true,
  "drop_empty_rows": true,
  "drop_empty_cols": true,
  "drop_duplicates": true,
  "type_convert": {"unit_price": "numeric", "order_date": "datetime"},
  "missing": {"mode": "drop", "columns": []},
  "outliers": {"method": "iqr", "action": "clip", "columns": []},
  "replace": [{"column": "city", "old": "北京市", "new": "北京"}],
  "filter": [{"column": "qty", "op": ">", "value": 0}]
}
```

缺失模式：`drop/mean/median/mode/constant/unknown/ffill/bfill/zero`。
异常值：`method=iqr|zscore`，`action=clip|remove|winsor`。

### 透视

```json
{"dataset_id":"...", "rows":["region"], "cols":["channel"], "values":["revenue"],
 "aggfunc":"sum", "margins":true, "date_grain":"month", "date_column":"order_date"}
```

聚合：`sum/mean/count/nunique/min/max/median/std/var`。

### 统计

`method` 取值：`descriptive/normality/variance/t_one/t_two/t_paired/anova/mann_whitney/wilcoxon/kruskal/chi_square/fisher/correlation/regression/logistic/pca/kmeans/timeseries/survival/ab_test/sample_size`。

常见参数：

- `t_two`: `{"column":"age","group":"treatment"}`
- `regression`: `{"y":"revenue","xs":["qty","cost"]}`
- `correlation`: `{"columns":["revenue","qty","cost"]}`
- `pca`: `{"columns":[...],"n_components":2}`
- `kmeans`: `{"columns":[...],"k":3}`
- `timeseries`: `{"date":"order_date","value":"revenue","periods":6}`
- `survival`: `{"time":"follow_up_days","event":"event","group":"treatment"}`
- `ab_test`: `{"group":"variant","success":"converted"}`

### 优化

- `production`: `{"products":[{"name":"A","profit":40,"labor":2,"material":3,"demand":60}],"labor_available":180,"material_available":240}`
- `transport`: `{"supply":[...],"demand":[...],"cost":[[...]]}`
- `staffing`: 见 `GET /api/optimize/models` 返回的 `params` 示例
- `knapsack`: `{"items":[{"name":"x","weight":...,"value":...}],"capacity":...}`
- `portfolio`: `{"returns":[[...]],"risk_aversion":...}`
- `pricing`: `{"a":...,"b":...,"cost":...}`
- `monte_carlo`: `{"n":10000,"price":...,"unit_cost":...,"demand_mean":...,"demand_sd":...}`

前端优化页用 JSON 文本编辑参数；后端统一返回 `result.metrics/tables/interpretation/chart`。

### 多表模型

```json
{
  "tables": [{"id":"...","name":"sales"},{"id":"...","name":"region"}],
  "relationships": [
    {"left_table":"sales","left_col":"region_id","right_table":"region","right_col":"region_id","how":"left"}
  ],
  "base": "sales",
  "name": "多表连接结果"
}
```

左表为多端（事实表），右表为一端（维表）。`join_tables` 会自动去重维表键并记录匹配率。

自动关系只认同名 `id/_id/_key/_code` 键：一端唯一率 ≥ 0.98、另一端覆盖率 ≥ 0.5 才建立；小表作维表，返回 `base` 为最大表。`POST /api/model/auto {"tables":[{"id","name"}]}` 会把推断关系、连接结果、SQLite 和结构一次返回。

### 文档理解

```json
{"files": ["report.pdf", "notes.docx"], "question": "核心结论和风险是什么？"}
```

支持 PDF / DOCX / PPTX / MD / TXT。无 AI key 时返回本地检索摘要与来源页；配置 `AI_BASE_URL/AI_API_KEY/AI_MODEL`（或 `OPENAI_*`）后走 OpenAI 兼容 `/chat/completions`，失败自动回退。扫描件 PDF 若无可提取文字会明确报错。

## Excel 模板

- 文件：`ROOT/app/static/template/Excel数据工作台.xlsm`
- 重建：`python builder\build_template.py`
- 检查/导出 PDF：`python builder\inspect_template.py`
- 模板数据：`ROOT/app/static/template/data/`
- 修改模板页版式/文案后必须重建；构建结束会保存并重开校验 3 表/2 关系/5 度量/透视/VBA。
- 本机 Solver 通过注册表 `HKCU\Software\Microsoft\Office\16.0\Excel\Options` 的 `OPEN`（`/R "...\SOLVER.XLAM"`）启用；VBA 的 `SolveProduction` 遍历 `AddIns` 匹配 `SOLVER`，不要用 `AddIns("Solver Add-in")` 直接索引。
- “设置工作路径”在 Excel 端通过改写 `WorkbookQuery.Formula` 中三条 `File.Contents("...")` 的根路径实现，随后 `RefreshAll`；Web 端保存到 `workspace/settings.json`，扫描用 `/api/folder/scan`。
- 模型透视必须用 `CubeFields`，不能用 `PivotFields`；OLAP 的 `PivotCache.RecordCount=0` 正常。
- 模型表名由 Excel 自动生成为 `查询`/`查询 1`，不要依赖名称，按 `SourceWorkbookConnection.Name` 映射。
- DAX 度量名用 ASCII（`TotalSales`），中文名通过透视字段 Caption 或表格显示名列。
- 模板查询是绝对路径；移动目录后改查询或重建。

## 测试

```bat
python -m unittest discover -s tests -v
```

验收基线：

- `business_sales_dirty.csv`：317 行 → 自动清洗 314 行，`unit_price` 转 numeric，日志含类型转换。
- 透视：region × channel，revenue，5×5（含总计）。
- 生产 LP：A=16/B=28/C=40，最大利润 3,680。
- 导出：多 sheet `.xlsx`，含封面/体检/清洗/透视/统计/优化/图表/明细。
- 模板：13 sheet、3 查询、3 模型表、2 关系、5 度量、2 datafields、3 切片器、20 页 PDF。
- 文件夹：临时目录 3 CSV + 1 MD → 3 表、1 文档、2 条自动关系；自动模型 360 行 × 22 列。
- 文档：DOCX/MD/PDF 上传、本地提问返回来源页；无 AI key 时 `mode=local`。
- P0：连接读取 360 行；字段映射 14 条；质量 6 条规则 100 分；任务执行 success 360 行。
- 报表：销售模板生成 4 个 KPI、3 张图表、>100KB 的 `.xlsx`。
- P1：16 个内置指标、6 个公式模板；场景快照创建/对比/锁定/恢复；PII 扫描 5 类字段；viewer 写操作 403；审计日志有记录。
- 任务窗格：`https://localhost:5443/static/addin/taskpane.html`、manifest、`/api/health` 均 200。
- 多行业样例：六组行业包关系推断匹配率均为 1.0；零售自动模型 720 行 × 24 列；营销/财务/医疗/制造/SaaS 均可导入并透视。
- 回归：`tests/test_engine.py` 当前 32 项（含多表样例包、缺失文档 404/400 回归）。

## 自测清单

```bat
python -m unittest tests.test_engine -q
python -m py_compile app\server.py engine\pivot.py engine\docs.py
node --check app\static\js\app.js
node --check app\static\js\p0.js
node --check app\static\js\p1.js
```

浏览器验收至少覆盖：导入 11 个样例之一 → 自动体检 → 清洗（看步骤日志）→ 透视（KPI 合计等于分组列合计）→ 统计（相关/回归）→ 模型（3 表自动关系）→ 文档（空态/上传）→ P0（连接/映射/质量/任务）→ P1（指标/场景/治理）→ 导出（多 Sheet）→ 移动端 390px 宽（底部导航可横向滚动，页面无横向溢出）。

本轮已修：

- 清洗类型转换 chip 只显示混合类型/自动方案列，避免把普通文本列全部标成“数值”。
- 透视 KPI/图按值字段汇总所有列维成员，不再只取第一列。
- 多表样例包一键加载并自动建模；模型结构 schema 兼容数组与 `{tables}` 两种返回。
- 缺失文档 `load_document` 返回 `None`，API 返回 400，不再 500。
- P1 角色显示短名“所有者/分析师/只读”；PII 数字型手机/证件也识别；任务窗格默认选最大数据集。

## 排错

- `pandas 3.0` 文本 dtype 是 `str`，判断文本列统一用 `engine.utils.is_text_series`，不要只判断 `object`。
- Excel COM 报“类 PivotTable 的 PivotFields 方法无效”是 OLAP 透视的正常行为，改用 `CubeFields`。
- `Connections.Add2` 挂起：不要用 `Excel.CurrentWorkbook()` 作为模型查询源，改用外部 CSV。
- `AddDataField` 远程过程调用失败：确认 M 查询里数值列已 `Table.TransformColumnTypes`，否则 SUM 度量会失败。
- 模板构建报 `VBProject` 不可访问：临时设置 `HKCU\Software\Microsoft\Office\16.0\Excel\Security\AccessVBOM=1`，构建后恢复。
- 端口 5000 被占用：先关掉旧的 `python app/server.py` 进程，或改 `start_workbench.py` 端口。

## 输出约定

- 回答用户时给出：使用的数据、关键数字、图表/报告路径、数据截止时间、已知限制。
- 不把原始数据或报告写到项目外；默认输出 `workspace/exports/` 或 `output/`。
- `samples/data/` 只放合成/脱敏数据；新增行业包按 `skills/industry-dataset-generator/SKILL.md` 生成并更新 `samples/README.md`，不要覆盖既有基础样例。
- 不修改 `examples/` 下的既有 SAS 示例，除非用户明确要求。
