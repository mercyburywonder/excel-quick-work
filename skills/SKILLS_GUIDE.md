# DataForge Skills 完整介绍与使用说明

适用版本：DataForge 1.2.1  
适用环境：Windows 10/11 + Microsoft Excel 365（仅保证 Office 365）  
仓库根目录：下称 `ROOT`，即本文件所在仓库的根目录。

DataForge 把 Excel 数据处理拆成两层：

- **Excel 原生层**：精装 `.xlsm` 模板，保留 Power Query、数据模型、OLAP 透视、切片器、VBA、Solver。
- **本地工作台层**：桌面窗口或浏览器页面，调用 Python 引擎完成导入、清洗、透视、统计、优化、建模、文档理解、P0 数据底座与 P1 语义层。

两个 Skill 是这套工具的“操作说明书 + 可复用工作流”，不是独立程序：

| Skill | 文件 | 解决什么问题 |
|---|---|---|
| `excel-data-workbench` | `skills/excel-data-workbench/SKILL.md` | 把 CSV/Excel 从原始表处理到可交付报告，覆盖分析全流程 |
| `industry-dataset-generator` | `skills/industry-dataset-generator/SKILL.md` | 生成可重复、无隐私风险的多行业事实表/维表/脏数据样例 |

---

## 一、先选对 Skill

| 你的目标 | 使用 |
|---|---|
| 清洗一张脏表、做透视、跑统计、导出 Excel 报告 | `excel-data-workbench` |
| 把多张表按主外键连接，生成 SQLite 并查询 | `excel-data-workbench` |
| 给 Excel 模板换数据路径、刷新 Power Query/透视 | `excel-data-workbench` |
| 建立可重复的连接器→字段契约→质量规则→定时任务 | `excel-data-workbench`（P0） |
| 统一指标口径、做场景快照、权限/审计/脱敏 | `excel-data-workbench`（P1） |
| 没有真实数据，需要零售/医疗/SaaS/制造/财务/营销样例 | `industry-dataset-generator` |
| 要做多表 Demo、脏数据教学、自动化验收数据 | `industry-dataset-generator`，再用 `excel-data-workbench` 验收 |
| 要新增一个行业包并注册到 UI | 两个 Skill 组合使用 |

一个简单的判断：

```text
有数据、要分析/交付        → excel-data-workbench
没数据、要造可复现样例      → industry-dataset-generator
新行业包 + UI 验收         → 先生成，再按工作台流程验收
```

---

## 二、通用准备

### 2.1 启动方式

**桌面版（推荐给最终用户）**

```text
软件\安装包\DataForge-Setup-1.2.1.exe     # 按用户安装
软件\安装包\DataForge-portable.zip        # 便携包，解压后运行 DataForge.exe
```

安装版默认安装到 `%LOCALAPPDATA%\Programs\DataForge`，运行数据在 `%LOCALAPPDATA%\DataForge`。桌面版会同时启动本地 Flask 服务和 Excel 任务窗格 HTTPS 服务。

**源码/开发模式**

```bat
cd 软件\源码
python start_workbench.py
```

打开 <http://127.0.0.1:5000>。依赖：

```bat
python -m pip install -r requirements.txt
```

桌面版打包依赖：

```bat
python -m pip install -r requirements-desktop.txt
```

### 2.2 目录约定

```text
软件/源码/app/             Flask 页面、静态资源、Excel 模板
软件/源码/engine/          导入、清洗、透视、统计、优化、建模、P0/P1 引擎
软件/源码/builder/         .xlsm 构建与检查脚本
软件/源码/desktop/         桌面启动器、Add-in HTTPS、PyInstaller/Inno 脚本
软件/源码/tests/           回归测试
软件/安装包/               安装包、便携包、模板、源码包
数据/样例数据/             合成样例 CSV
数据/生成脚本/             样例生成脚本
数据/运行数据/             运行时数据（不要提交到 Git）
演示素材/网页作品集/       静态简历页
演示素材/截图/             README 和作品集截图
skills/                    两个 Skill 与完整指南
```

运行数据默认在 `数据/运行数据`；桌面版在 `%LOCALAPPDATA%\DataForge`。不要把 `数据/运行数据/` 当源码目录，也不要把真实业务数据提交到仓库。

### 2.3 适用边界

- 仅保证 Windows + Microsoft Excel 365；WPS/Excel 2016 不保证数据模型/VBA 行为。
- Excel 单表约 104 万行上限；更大数据先用 SQLite 聚合。
- PDF/Word 只做文本提取，不做扫描件 OCR。
- AI 问答是可选项；未配置 key 时使用本地检索摘要。
- Excel、Power Query、数据模型、VBA、Solver 不打包进 exe，使用本机 Office。

---

## 三、Skill：excel-data-workbench

### 3.1 它能做什么

| 模块 | 能力 |
|---|---|
| 导入 | CSV/TSV/XLSX/XLSM；多编码、分隔符、表头识别；质量分、字段画像、预览 |
| 清洗 | 表头规范化、去空格、空值、去重、类型转换、缺失值、IQR/zscore 异常值、替换、过滤 |
| 透视 | 多行/多列/多值、9 种聚合、日期粒度、总计、图 |
| 多表模型 | 事实表+维表、自动关系、SQLite、只读 SQL、连接日志/匹配率 |
| 统计 | 21 个方法：描述、正态/方差、t/ANOVA/非参数、卡方/Fisher、相关/回归、PCA/聚类、时间序列、生存、A/B、样本量 |
| 优化 | 生产 LP、运输 LP、排班 MILP、背包 0-1、组合 SLSQP、定价非线性、蒙特卡洛 |
| 可视化 | 10 类图、主题 JSON、图表素材库 |
| 文档 | PDF/DOCX/PPTX/MD/TXT 提取、分页阅读、关键词/摘要、来源可追溯问答 |
| P0 | 连接器、字段契约、质量规则、定时任务、行业报表模板 |
| P1 | 指标字典、公式库、场景版本、权限/审计/脱敏、Excel 任务窗格 |
| Excel | 原生 `.xlsm`、Power Query、模型、透视、切片器、VBA、Solver |

### 3.2 何时使用

- 用户给来一张 CSV/Excel，要求“看看数据、清洗、做透视、出报告”。
- 要比较多组样本、做相关/回归/方差分析/生存分析。
- 要在人工、原料、需求约束下求最大利润，或做蒙特卡洛模拟。
- 要合并订单表、区域表、产品表，做多表统计。
- 要给业务方一个可点击的本地工具，而不是一堆脚本。
- 要维护带 Power Query/数据模型/VBA 的 Excel 交付模板。

不适用：

- 需要多人实时协作、细粒度服务端权限的 Web BI。
- 需要实时流处理/亿级数据仓库。
- 需要替代 Excel 的在线表格产品。

### 3.3 最短工作流（UI）

1. **导入**：拖入文件或整个文件夹；右侧可选 11 个样例，六组“多表包”会自动建模型。
2. **体检**：看质量分、缺失、重复、字段类型、异常值。
3. **清洗**：先“自动体检”，确认规则后“应用清洗”；清洗会生成新数据集，不覆盖原表。
4. **透视**：选行/列/值/聚合；KPI 和快速图应等于分组明细合计。
5. **统计**：选方法和参数；结果含指标、表格、解释和图。
6. **优化**：选模型，编辑 JSON 参数，运行后看解、约束使用和汇总。
7. **模型**：多表上传/文件夹导入 → 设关系或“一键自动建模” → 生成 SQLite → 只读 SQL。
8. **文档**：上传 PDF/Word/PPT/Markdown，阅读、提问、看来源页。
9. **P0**：连接器 → 字段契约 → 质量规则 → 定时任务 → 报表模板。
10. **P1**：指标词典 → 场景版本 → 治理与审计 → Excel 任务窗格。
11. **导出**：生成多 Sheet Excel 报告，下载到本机。

### 3.4 API 工作流

所有写操作成功返回 `{ok:true,...}`，失败返回 `{ok:false,error:"..."}`。

```text
POST /api/upload                  multipart file，可选 sheet
POST /api/sample                  {"file":"business_sales_dirty.csv"}
POST /api/sample/pack             {"pack":"retail"}
POST /api/clean/auto              {"dataset_id":"..."}
POST /api/clean                   {"dataset_id":"...","config":{...}}
POST /api/pivot                   rows/cols/values/aggfunc
POST /api/stats                   {"dataset_id","method","params"}
POST /api/optimize                {"model","params"}
POST /api/model/upload            multipart files
POST /api/model/auto              {"tables":[{"id","name"}]}
POST /api/model/join              tables/relationships/base/name
POST /api/model/sql               {"path","sql","limit"}
POST /api/folder/scan             {"path":"D:\\data"}
POST /api/doc/upload              multipart files
POST /api/doc/ask                 {"doc_id","question"}
POST /api/export                  导出工作簿
```

导入后先保存返回的 `dataset.id`；清洗、映射、连接都会产生新的数据集，后续步骤要使用新 id，不要一直用原始 id。

### 3.5 关键参数示例

清洗：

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

透视：

```json
{"dataset_id":"...", "rows":["region"], "cols":["channel"], "values":["revenue"],
 "aggfunc":"sum", "margins":true, "date_grain":"month", "date_column":"order_date"}
```

统计常见参数：

- `t_two`: `{"column":"age","group":"treatment"}`
- `regression`: `{"y":"revenue","xs":["qty","cost"]}`
- `correlation`: `{"columns":["revenue","qty","cost"]}`
- `pca`: `{"columns":[...],"n_components":2}`
- `kmeans`: `{"columns":[...],"k":3}`
- `timeseries`: `{"date":"order_date","value":"revenue","periods":6}`
- `survival`: `{"time":"follow_up_days","event":"event","group":"treatment"}`
- `ab_test`: `{"group":"variant","success":"converted"}`

优化：

- `production`: 产品利润/人工/原料/需求 + 资源上限
- `transport`: 供应、需求、运输成本矩阵
- `staffing`: 班次需求、可用工时、成本
- `knapsack`: 物品重量/价值 + 容量
- `portfolio`: 收益率矩阵 + 风险厌恶
- `pricing`: 价格/需求/成本参数
- `monte_carlo`: 分布、均值、标准差、模拟次数

### 3.6 多表模型约定

- 左表是“多端”事实表，右表是“一端”维表。
- 关系键同名，例如 `sales.region_id → region.region_id`。
- 维表主键必须唯一；事实表覆盖率建议 ≥ 95%。
- 自动推断只认同名 `id/_id/_key/_code` 键，一端唯一率 ≥ 0.98、另一端覆盖率 ≥ 0.5。
- 连接结果会去重维表键，避免行数放大；连接日志记录匹配率。
- 多表包会返回 `model.tables`（含 id/name/rows/columns）、关系、SQLite 路径和 schema；加载后可以直接继续一键建模/查询。

### 3.7 Excel 模板

文件：`软件/源码/app/static/template/Excel数据工作台.xlsm`

重建：

```bat
python builder\build_template.py
```

检查/导出 PDF：

```bat
python builder\inspect_template.py
```

模板包含：

- 首页导航、销售明细、区域/产品维表、清洗演示、数据模型、透视看板、统计分析、优化模拟、可视化、使用说明。
- 3 个 Power Query、3 个模型表、2 条关系、5 个 DAX 度量、OLAP 透视、3 个切片器、2 张图、VBA 导航和刷新。
- 首页「设置数据路径」会改写三条查询的 `File.Contents` 根路径；移动工作簿后用它重选 `data/` 文件夹，或重建模板。
- 模板查询是构建时绝对路径；这是当前已知限制。

常用模板规则：

- 模型透视必须用 `CubeFields`，不能用 `PivotFields`；OLAP 的 `PivotCache.RecordCount=0` 是正常的。
- 模型表名可能自动变成 `查询`/`查询 1`，不要依赖名称；按 `SourceWorkbookConnection.Name` 映射。
- DAX 度量名用 ASCII（`TotalSales`），中文显示名通过 Caption/显示列处理。
- 模型数值列必须在 M 查询里 `Table.TransformColumnTypes`，否则 `SUM` 度量会失败。
- `AccessVBOM` 只在构建时临时开启，构建脚本结束会恢复。

### 3.8 数据底座 P0

流程：

```text
连接器 → 字段契约 → 质量规则 → 定时任务 → 报表模板
```

- 连接器：CSV/Excel、SQLite、HTTP JSON API、ODBC（需 pyodbc）。
- 字段契约：源字段→标准字段，统一日期/金额/主体/科目。
- 质量规则：非空、唯一、枚举、范围、正则、长度、重复；high 阻断、medium 警告、low 提示。
- 定时任务：连接→映射→数据集→质量；任务运行时才执行，日志在 `数据/运行数据/job_runs.json`。
- 报表模板：销售/医疗/互联网/财务；字段不足会降级为通用摘要。

P0 适合“每天/每周同一套数据要重复处理”的场景；一次性分析不必上 P0。

### 3.9 语义层 P1

- 指标：16 个内置指标（销售额、毛利率、订单数、客单价、受试者数、CTR 等），支持自定义。
- 公式库：DAX/Excel/Pandas 模板，可复制到 Excel/Power BI。
- 场景：快照含 fingerprint/schema/缺失/重复/数值统计，可对比、恢复、锁定。
- 治理：本地角色 owner/analyst/viewer；viewer 写操作 403；PII 扫描/脱敏；审计日志；导出水印。
- Add-in：桌面版启动 `https://localhost:5443`；Excel 上传 `软件/源码/app/static/addin/manifest.xml` 后打开任务窗格。首次证书信任需要 Windows 确认，未确认时按 README 手动导入证书。

### 3.10 常用配方

**月度销售报告**

1. 导入 `business_sales.csv` 或零售包。
2. 体检，确认日期/金额类型。
3. 清洗（只做必要规则）。
4. 透视：区域×渠道×销售额/毛利率。
5. 统计：相关/回归（销售额 ~ 销量/折扣）。
6. 导出报告。
7. 需要模板时，用 Excel 模板的透视/图表/设置数据路径。

**临床试验组间比较**

1. 导入 `medical_clinical.csv`。
2. 体检，确认年龄/随访天数/事件字段。
3. 描述统计 + 正态性/方差齐性。
4. 两组 t 检验或 Mann-Whitney；生存分析用 Kaplan-Meier/log-rank。
5. 导出报告，保留方法、样本量、p 值和限制。

**互联网漏斗**

1. 导入 `internet_funnel.csv`。
2. 按渠道/日期做曝光→点击→注册→付费透视。
3. 计算 CTR/转化率；A/B 测试比较变体。
4. 时间序列看趋势和季节项。

**多表零售**

1. 点零售多表包，或上传 `retail_sales.csv` + `retail_stores.csv` + `retail_products.csv`。
2. 确认 `store_id`/`product_id` 关系。
3. 一键自动建模，检查连接日志 720→720。
4. SQL 查询或透视；导出。

**数据质量审计**

1. P0 建连接。
2. 选行业字段契约，自动推断/匹配。
3. 质量规则：主键非空唯一、金额范围、日期非空、枚举。
4. 运行质量，保存规则集；配置定时任务。
5. 异常清单导回 Excel，修复后重跑。

### 3.11 验收与排错

```bat
python -m unittest tests.test_engine -q
python -m py_compile app\server.py engine\pivot.py engine\docs.py
node --check app\static\js\app.js
node --check app\static\js\p0.js
node --check app\static\js\p1.js
```

浏览器至少走一遍：

```text
导入 → 体检 → 清洗 → 透视 → 统计 → 模型 → 文档 → P0 → P1 → 导出
```

常见问题：

| 现象 | 处理 |
|---|---|
| 端口 5000 被占用 | 关闭旧 Python 服务，或改用其他端口 |
| 透视数值为空 | 检查数值列是否混入“元”/千分位，先做类型转换 |
| 关系推断不到 | 检查键同名、维表唯一、事实表覆盖率 |
| 文档问答 400 | 文档可能未成功提取文本，或 id 不存在 |
| 模板透视字段无效 | 这是 OLAP 透视，改用 `CubeFields` |
| 模板刷新失败 | 检查 `data/` 路径，点“设置数据路径”或重建 |
| 任务窗格证书错误 | 手动信任 `localhost.pem` 后重启 Excel |

---

## 四、Skill：industry-dataset-generator

### 4.1 何时使用

- 要给 DataForge 增加行业样例/演示数据。
- 要测试多表关系、清洗、质量规则、P1 指标，但没有真实数据。
- 要做销售/临床/漏斗/零售/医院/SaaS/制造/财务/营销 Demo。
- 要固定 seed、可重复生成、可进 CI 的验收数据。

不用于：生成真实患者/客户信息、伪造对外统计结论、替代真实业务抽样。

### 4.2 数据设计原则

1. 合成、可重复：固定 seed，不使用真实姓名/电话/证件/邮箱。
2. 事实表 + 维表：事实表放事件，维表放实体属性；主键统一 `<entity>_id`。
3. 粒度写清楚：一行代表什么，写进 `industry_pack.json` 和 `数据/README.md`。
4. 关系可推断：外键同名；维表主键唯一率 100%；事实表覆盖率 ≥ 95%。
5. 指标可算：至少有金额/数量/日期/分类/比率字段。
6. 脏数据单独文件：`<name>_dirty.csv`，保留 200–500 行。
7. 口径一致：金额单位、比率 0–1 或 0–100、日期格式写清楚。

### 4.3 目录与元数据

```text
数据/
  generate_industry_pack.py
  README.md
  data/
    retail_sales.csv
    retail_stores.csv
    retail_products.csv
    retail_sales_dirty.csv
    industry_pack.json
```

`industry_pack.json` 每个行业包含 id/label/industry/description/tables/analyses；每张表记录 file/role/rows/keys。

### 4.4 生成流程

1. 用 `numpy.random.default_rng(SEED)`，不用全局随机。
2. 先造维表（8–15 行），再造事实表（300–1000 行）；外键从维表主键采样。
3. 金额 = 单价 × 数量 × (1-折扣)；成本/利润保持可解释。
4. 日期覆盖 6–12 个月；保留退款、缺货、异常大额等业务异常，但不破坏关系。
5. 脏数据只变换干净事实表：重复 3–5 行、空格、日期混格式、金额“元”/千分位、少量缺失和异常值。
6. 重新生成后更新 `industry_pack.json`、`数据/README.md`、`软件/源码/app/server.py` 的 `SAMPLES`。
7. 不把生成文件写进 `数据/运行数据/`。

### 4.5 验证

```bat
python 数据\generate_industry_pack.py
python -m unittest tests.test_engine -q
```

抽检关系：

```python
import pandas as pd
from engine.modeling import infer_relationships

tables = {n: pd.read_csv(f"数据/样例数据/{n}") for n in
          ["retail_sales.csv", "retail_stores.csv", "retail_products.csv"]}
rels, base = infer_relationships(tables)
print(base, rels)   # 期望 2 条，match_rate=1.0
```

验收标准：

- 行数/主键/关系与元数据一致，匹配率 ≥ 0.98。
- 干净样例质量分 ≥ 99；脏数据明显更低且能触发清洗。
- `/api/sample` 可加载；多表能通过 `/api/model/auto` 生成连接结果。
- P1 指标至少能算 3 个值。
- README 的口径/单位/日期/主键与文件一致。

### 4.6 接入新行业包

1. 生成 CSV 和 `industry_pack.json` 条目。
2. 在 `软件/源码/app/server.py` 的 `SAMPLES` 增加单表或 pack/files。
3. UI 卡片加 `data-pack`（多表包）或 `data-file`（单表）。
4. 跑 `软件/源码/tests/test_engine.py`，并在浏览器点一次多表包，确认跳到模型页、关系/行数/SQL 正常。
5. 更新 `数据/README.md` 和 `skills/excel-data-workbench/SKILL.md` 的样例表。

---

## 五、两个 Skill 组合

### 场景 A：新增一个行业 Demo

```text
industry-dataset-generator 生成事实/维表
  → 注册 SAMPLES + UI 卡片
  → excel-data-workbench 导入 → 多表模型 → 透视/统计
  → 导出报告
```

### 场景 B：真实业务数据交付

```text
导入真实数据
  → 体检/清洗
  → P0 字段契约 + 质量规则
  → P1 指标/场景
  → 透视/统计/图
  → 导出报告/Excel 模板
```

### 场景 C：每月重复报表

```text
P0 连接器 → 字段契约 → 质量规则 → 定时任务
  → 每次运行生成新数据集
  → P1 场景快照对比
  → 报表模板导出
```

### 场景 D：Excel 用户自助

```text
Desktop 启动 → 顶部「Excel 模板」打开 .xlsm
  → 首页「设置数据路径」选 data/
  → 刷新全部数据
  → 透视/切片器/图表
  → Excel 任务窗格读取指标/场景
```

---

## 六、Skill 编写规范（后续扩展）

新增 Skill 时：

1. 放在 `skills/<kebab-name>/SKILL.md`，frontmatter 只写 `name` 和 `description`。
2. `description` 写“何时使用 + 能做什么 + 触发词”，不要写营销话术。
3. 正文先写“何时使用/不适用”，再写最短流程、参数、验收、排错。
4. 路径用仓库相对路径或 `ROOT`，不要写 `E:\...` 这类个人机器路径。
5. 命令用 `python`/`node`，不要绑定本机 Python 绝对路径。
6. 不写密钥、真实数据、内部地址；示例用 `example.com` 和合成数据。
7. 大段参考内容放 `references/`，SKILL.md 只保留决策和入口。
8. 改动 API/命令后同步更新 README、数据/README 和测试。

---

## 七、验证与发布

### 7.1 回归

```bat
python -m unittest tests.test_engine -q
python -m py_compile app\server.py engine\pivot.py engine\docs.py
node --check app\static\js\app.js
node --check app\static\js\p0.js
node --check app\static\js\p1.js
```

当前基线：32 项测试通过；11 个 UI 样例、6 个多表包；零售包 720 行 × 24 列、2 条关系。

### 7.2 桌面包

```bat
python -m pip install -r requirements-desktop.txt
powershell -ExecutionPolicy Bypass -File desktop\build.ps1
```

构建后至少验证：

```text
DataForge.exe --smoke
解压 portable zip → DataForge.exe --smoke
安装包静默安装 → DataForge.exe --smoke
```

### 7.3 GitHub 仓库边界

建议提交：

- `软件/源码/app/`、`软件/源码/engine/`、`软件/源码/builder/`、`软件/源码/desktop/`（源码与脚本）
- `数据/样例数据/`、`数据/生成脚本/`（合成数据与生成脚本）
- `skills/`、`软件/源码/tests/`
- `README.md`、`软件/源码/requirements*.txt`、启动脚本
- `软件/源码/app/static/template/Excel数据工作台.xlsm`（约 550KB）
- `演示素材/网页作品集/`、`演示素材/截图/`

不要提交：

- `数据/运行数据/`（运行数据、审计、连接、场景）
- `软件/安装包/`、`软件/源码/build/`、`软件/源码/dist/`、`output/`（大文件/构建产物）
- `*.pem`、`*.key`、`.env`、日志
- `%LOCALAPPDATA%\DataForge` 下的用户数据

发布包放 GitHub Releases，不放 Git 历史；仓库只保留源码和可复现构建脚本。

---

## 八、已知边界

- Add-in 首次证书信任需要 Windows 交互确认；未确认时 Excel 会报证书错误。
- P1 权限是单机本地角色，不是多用户服务端权限。
- PDF/Word 是文本提取，扫描件需要 OCR（当前未内置）。
- AI 问答是可选能力；无 key 时只做本地检索摘要。
- 定时任务只在桌面程序运行时执行；没有 Windows 服务、文件夹监控、失败自动重试、版本链。
- Excel 模板 Power Query 使用绝对路径，移动后需“设置数据路径”或重建。
- 原生模板的 21 个统计方法是目录/入口，逐项计算在 Web 工作台完成。

---

## 九、故障排查

| 现象 | 原因/处理 |
|---|---|
| 页面打不开 | 检查 5000 端口、`/api/health`、是否有旧进程占用 |
| 样例加载失败 | 检查 `数据/样例数据` 文件是否存在，`SAMPLES` 文件名字段是否一致 |
| 多表包不跳模型页 | 检查 `/api/sample/pack` 返回的 `model` 和 `tables[].id` |
| 透视合计不对 | 检查值字段是否汇总所有列维成员，数值列是否已转换 |
| 统计报样本不足 | 检查缺失值/分组数/样本量；结果里会写前提 |
| 模型连接行数放大 | 检查维表主键是否唯一、关系方向是否反了 |
| 文档问答 400 | 文档不存在或没有可提取文本；先看 `/api/docs` |
| P1 指标算不出 | 字段名不匹配；先做字段映射，或改指标公式 |
| Add-in 证书错误 | 手动信任 `%LOCALAPPDATA%\DataForge\addin_cert\localhost.pem` |
| 打包后图表缺失 | 确认 `软件/源码/engine/export.py` 使用 `STATIC/generated` 输出目录 |
| 代理导致本地服务超时 | 健康检查绕过代理，使用 `ProxyHandler({})` |

---

## 十、最短上手清单

```text
1. 双击安装包或解压便携包。
2. 打开「数据导入」，点一个行业样例。
3. 看数据体检 → 自动清洗 → 应用清洗。
4. 做一次透视，确认 KPI 与明细合计一致。
5. 跑一次相关/回归。
6. 点零售多表包，看模型页 3 表/2 关系/SQL。
7. 上传一个 PDF/Word，问一个带来源的问题。
8. 打开 P0 建连接/质量规则，打开 P1 看指标/场景。
9. 导出 Excel 报告。
10. 顶部「Excel 模板」打开 .xlsm，点「设置数据路径」后刷新。
```

完成这 10 步，两个 Skill 的主路径就都跑通了。
