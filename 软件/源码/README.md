# DataForge · Excel 数据工作台

面向商业、医药、互联网等行业数据的一套本地分析与交付工具：
**精装 Excel 原生工作簿 + 浏览器工作台 + Python 分析引擎 + P0 数据底座 + P1 语义层/治理**。

数据只在本机处理，不上传云端。只保证 Microsoft Excel 365（Windows）。

![DataForge 数据导入页](../../演示素材/截图/ui-import.png)

![工作路径设置](../../演示素材/截图/ui-work-path.png)

![文档理解页](../../演示素材/截图/ui-docs.png)

![P0 数据底座](../../演示素材/截图/ui-p0.png)

![P1 语义层](../../演示素材/截图/ui-p1.png)

> 两个 Skill 的完整介绍、选型、流程、参数、验收与排错，见 [../../skills/SKILLS_GUIDE.md](../../skills/SKILLS_GUIDE.md)。仓库自带 `skills/excel-data-workbench/SKILL.md` 与 `skills/industry-dataset-generator/SKILL.md`。

---

## 网页版作品集

[演示素材/网页作品集](../../演示素材/网页作品集/) 是可直接用于简历/面试的单页作品集：三个可复现案例、11 张功能截图、架构、能力证据、简历条目和轻量下载。页面不依赖 CDN/外部字体，数据全部来自合成样例。

```powershell
python -m http.server 8080 --directory "../../演示素材/网页作品集"
```

打开 <http://127.0.0.1:8080/>。上线前在 `演示素材/网页作品集/config.js` 填入姓名、GitHub、Releases 和邮箱；留空字段会自动隐藏。部署与内容维护见 [作品集 README](../../演示素材/网页作品集/README.md)，数字口径见 [METRICS](../../演示素材/网页作品集/METRICS.md)。

---

## 0. 桌面版（双击运行，推荐）

不装 Python、不敲命令，任选一种：

```text
..\安装包\DataForge-Setup-1.2.1.exe     # 推荐：按用户安装，自动创建开始菜单快捷方式
..\安装包\DataForge-portable.zip        # 便携包，解压后双击 DataForge.exe
```

安装版按当前用户安装到 `%LOCALAPPDATA%\Programs\DataForge`，不需要管理员权限。首次启动会在 `%LOCALAPPDATA%\DataForge` 建立工作区（数据集、文档、设置、日志），不会改动安装目录。安装包与便携包的 SHA256 见 `..\安装包\SHA256SUMS.txt`。

桌面版 = 原生窗口（pywebview/WebView2）+ 本地 Flask 服务 + 内置 Python 引擎/前端/Excel 模板；Excel 仍是主分析界面。顶部「Excel 模板」按钮会用 **Microsoft Excel** 打开内置 `.xlsm`（即使系统默认关联被 WPS 占用），「设置工作路径」「文件夹拖入」「文档理解」「一键建模」与 Web 版完全一致。

- 未安装 Python 的机器需要 WebView2 Runtime；Windows 11 / 新版 Windows 10 通常已自带。
- 只保证 Windows + Microsoft Excel 365；Excel、Power Query、数据模型、VBA、Solver 不打包进 exe，需本机 Excel 提供。
- exe 未做代码签名，SmartScreen 可能提示“未知发布者”，选择“仍要运行”。
- 安装包由 Inno Setup 6 编译：`"%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" desktop\installer.iss`，输出 `..\安装包\DataForge-Setup-1.2.1.exe`；中文语言文件随项目放在 `desktop\ChineseSimplified.isl`。

重新打包：

```bat
python -m pip install -r requirements-desktop.txt
powershell -ExecutionPolicy Bypass -File desktop\build.ps1
```

---

## 1. 两条使用路径

### A. 浏览器工作台（推荐日常分析）

```bat
start_workbench.bat
```

或：

```bat
python start_workbench.py
```

打开 <http://127.0.0.1:5000>。左侧 11 个页面：

1. **数据导入**：CSV / XLSX / XLSM，自动识别编码、分隔符、表头，生成质量分与字段画像。
2. **数据底座（P0）**：连接器、字段契约、质量规则、定时任务、行业报表模板；把一次性分析变成可复用的数据流水线。
3. **语义层（P1）**：指标字典、DAX/Excel/Pandas 公式库、场景快照与版本对比、权限/审计/脱敏、Excel 任务窗格入口。
4. **清洗处理**：自动方案或 JSON 规则；空值、异常值、去重、类型转换、文本清理、筛选。
5. **数据透视**：多行/多列/多值、9 种聚合、日期粒度、总计与图表。
6. **多表模型**：事实表 + 维表连接，生成 SQLite，只读 SQL 查询；支持文件夹扫描后自动推断关系。
7. **统计分析**：21 个方法，8 组（描述、正态/方差、t/ANOVA/非参数、卡方/Fisher、相关/回归、PCA/聚类、时间序列、生存/A-B）。
8. **优化模拟**：7 个模型（生产 LP、运输 LP、排班 MILP、背包 0-1、组合 SLSQP、定价非线性、蒙特卡洛）。
9. **可视化**：10 类图表，主题 JSON 一键换色，图表进入素材库。
10. **文档理解**：PDF / DOCX / PPTX / MD 本地解析、分页阅读、关键词与摘要、来源可追溯的提问；配置 AI key 后自动切换生成式回答。
11. **导出报告**：10 个 sheet 的 Excel 报告，含数据体检、清洗日志、透视、统计、优化、图表与明细。

### P0 数据底座

「数据底座」页把数据源、字段口径、质量门槛和定时产出串成一条可重复的流水线：

- **连接器**：CSV/TSV、Excel、SQLite、HTTP JSON API、ODBC（本机有 pyodbc 时启用）。连接配置保存在本机，支持测试、读取为数据集。
- **字段契约**：sales / medical / internet / finance 四套模板，自动推断源字段 → 标准字段；日期、数值、布尔类型统一；契约可保存复用。
- **质量规则**：非空、唯一、枚举、范围、正则、长度、重复行；high / medium / low 三级，high 问题会阻断任务产出；支持行业质量包、智能建议和规则集保存。
- **定时任务**：连接 → 映射 → 数据集 → 质量检查；可设间隔（最小 60 秒）、暂停/启用、手动运行、运行日志与失败记录。调度器每 5 秒检查一次。
- **报表模板**：销售经营分析、临床研究概览、互联网增长简报、财务经营摘要；生成带行业 KPI、透视、图表和明细的 Excel，下载到 `../../数据/运行数据/exports/`。

对应 API：`/api/p0/catalog`、`/api/connections`、`/api/mappings`、`/api/qualities`、`/api/jobs`、`/api/report/templates`、`/api/report/build`。完整参数以 `GET /api/p0/catalog` 和页面表单为准。

### P1 语义层、版本与治理

- **指标字典**：16 个内置指标（销售、成本、毛利、订单、客单、临床、互联网、财务），支持自定义指标；公式用安全 AST 求值，禁止属性访问、下标、导入和推导式，只允许统计函数白名单。
- **公式库**：DAX / Excel / Pandas 共 6 个模板（总计、毛利率、同比、滚动 12 个月等），可在模板中复制到 Excel/Power BI。
- **场景与版本**：把当前数据集保存为带指纹、行数/字段数/缺失/重复和数值统计的快照；支持锁定、对比、恢复、删除。锁定快照不可删除。
- **治理**：owner / analyst / viewer 三种本地角色（viewer 写操作 403）；姓名、电话、邮箱、身份证、银行卡、地址的 PII 扫描与脱敏；操作审计日志；导出 Excel 页脚水印。
- **Excel 任务窗格**：`app/static/addin/manifest.xml` + `taskpane.html`。桌面版启动时会在 `https://localhost:5443` 提供任务窗格；源码版也可单独运行 `python desktop/addin_server.py`。Excel 中通过「插入 → 加载项 → 我的加载项 → 上传 manifest」加载，任务窗格可读取数据集、计算指标并插入摘要。
  首次启动会生成当前用户自签证书并尝试加入根存储；Windows 可能弹出一次证书安全警告，需要确认。如果任务窗格报证书错误，可手动把 `%LOCALAPPDATA%\DataForge\addin_cert\localhost.pem` 导入「当前用户 → 受信任的根证书颁发机构」。未安装 Excel/Office.js 时仍可在浏览器预览。

对应 API：`/api/p1/catalog`、`/api/metrics`、`/api/metrics/evaluate`、`/api/scenarios`、`/api/security`、`/api/security/scan`、`/api/security/mask`。

### 工作路径与整文件夹导入

顶栏「设置工作路径」按钮可保存一个本机目录；「扫描并导入」会递归识别表格和文档。也可以把整个文件夹直接拖到导入页：多张表会进入模型页并自动推断同名键关系，点「一键自动建模」即可生成连接结果、SQLite 与 SQL 查询。文件夹中的文档会进入「文档理解」资料库。

### B. Excel 原生模板

模板文件：

```text
app/static/template/Excel数据工作台.xlsm
```

在浏览器「导出报告」页点「下载模板」，或直接打开该文件。

模板包含 13 个 sheet：首页导航、销售明细、区域/产品维表、清洗演示、数据模型、透视看板、统计分析、优化模拟、可视化、使用说明，以及隐藏的图表数据/设置页。

- Power Query：`qSales`、`qRegion`、`qProduct` 三张查询，刷新后进入数据模型。
- 数据模型：3 张表、2 条多对一关系、5 个 DAX 度量（ASCII 名，中文显示）。
- 透视看板：OLAP 透视（区域 × 渠道 × 销售额/毛利率），3 个切片器，2 张原生图。
- 优化模拟：生产 LP + 100 次蒙特卡洛；本机已启用 Excel Solver，未加载时自动填入预计算示例解。
- 首页按钮：刷新全部数据、打开 Web 工作台、**设置数据路径**；选择 `data/` 文件夹后会改写三条查询的 `File.Contents` 路径并刷新，移动工作簿后无需重建。
- VBA：首页导航、刷新全部数据、打开 Web 工作台、设置数据路径、求解按钮。

> 模板中的 Power Query 使用构建时的**绝对路径**；移动目录后可直接点首页「设置数据路径」选择新的 `data/` 文件夹，或重新运行 `builder/build_template.py`。

### 本机 Solver

已通过注册表启用 Excel 自带 Solver：

```text
HKCU\Software\Microsoft\Office\16.0\Excel\Options
OPEN = /R "C:\Program Files\Microsoft Office\root\Office16\Library\SOLVER\SOLVER.XLAM"
```

打开 Excel 后 `AddIns` 中 `SOLVER.XLAM` 的 `Installed` 为 `True`。模板「优化模拟」页的「用 Solver 求解」会激活工作表并调用 `Solver.xlam!Solver*`；Solver 不可用时自动写入预计算示例解（A=16 / B=28 / C=40，利润 3,680），不会让按钮无响应。

---

## 2. 环境

已在 Windows 11 + Microsoft 365（Excel 16.0.20625）+ Python 3.13.2 验证。

```bat
python -m pip install -r requirements.txt
```

依赖：pandas、numpy、scipy、scikit-learn、matplotlib、seaborn、openpyxl、XlsxWriter、Flask、pywin32，以及文档解析用的 python-docx、python-pptx、pypdf、pdfplumber、PyMuPDF、requests。

Excel 模板构建还依赖：

- Microsoft Excel 365（COM 自动化）
- 允许 VBA 工程访问（构建脚本会临时设置 `AccessVBOM`，完成后恢复）
- Excel Solver 加载项（本机已通过注册表 `OPEN` 启用；没有时模板仍会用预计算示例解）

---

## 3. 目录

```text
excel_data_workbench/
├─ app/
│  ├─ server.py                 Flask API 与页面
│  ├─ templates/index.html      单页工作台
│  └─ static/
│     ├─ css/style.css
│     ├─ js/app.js
│     ├─ themes/*.json          4 套主题
│     └─ template/              .xlsm 与模板数据
├─ engine/
│  ├─ io_utils.py               导入与类型识别
│  ├─ profile.py                数据体检
│  ├─ cleaning.py               清洗
│  ├─ pivot.py                  透视
│  ├─ stats.py                  21 个统计方法
│  ├─ optimize.py               7 个优化/模拟模型
│  ├─ charts.py                 matplotlib 图表
│  ├─ modeling.py               多表连接、关系推断与 SQLite
│  ├─ docs.py                   PDF/Word/PPT/Markdown 解析与问答
│  ├─ connectors.py             CSV/Excel/SQLite/API/ODBC 连接器
│  ├─ mapping.py                字段契约与类型统一
│  ├─ quality.py                质量规则与评分
│  ├─ jobs.py                   定时任务与调度器
│  ├─ reports.py                行业报表模板
│  ├─ metrics.py                指标字典与安全公式求值
│  ├─ scenarios.py              场景快照/版本对比
│  ├─ security.py               角色/审计/PII 脱敏
│  ├─ export.py                 多 sheet Excel 报告
│  └─ store.py                  数据集/状态缓存
├─ builder/
│  ├─ prepare_template_data.py  生成模板 CSV
│  ├─ build_template.py         COM 构建 .xlsm
│  └─ inspect_template.py       结构检查与 PDF 预览
├─ tests/                       引擎回归测试
├─ desktop/                     桌面启动器、图标、PyInstaller/Inno 脚本
├─ requirements.txt             运行依赖
├─ requirements-desktop.txt     桌面打包依赖
├─ start_workbench.py/.bat      源码版启动入口
└─ README.md                    本文件

同仓库兄弟目录：
├─ ../安装包/                   安装包、便携包、模板、源码包
├─ ../../数据/样例数据/         11 组行业样例 CSV
├─ ../../数据/生成脚本/         样例生成脚本
├─ ../../数据/运行数据/         运行时工作区（不提交）
├─ ../../演示素材/网页作品集/   静态简历页
└─ ../../skills/                两个 Skill 与完整指南
```

---

## 4. 统计与优化能力

**统计（21）**：描述统计、Shapiro-Wilk/Levene/Bartlett、单样本/双样本/配对 t、单因素 ANOVA、Mann-Whitney/Wilcoxon/Kruskal-Wallis、卡方/Fisher、Pearson/Spearman、OLS/Logistic、PCA、K-Means、移动平均/趋势/季节、Kaplan-Meier/log-rank、A/B 检验、样本量。

**优化（7）**：

- `production`：线性规划，最大利润
- `transport`：运输问题
- `staffing`：整数排班
- `knapsack`：0-1 背包
- `portfolio`：均值-方差组合（SLSQP）
- `pricing`：非线性定价
- `monte_carlo`：正态/对数正态/三角分布，亏损概率、VaR、直方图

---

## 5. 多行业样例

UI「数据导入 → 行业样例」内置 11 个入口，全部为合成数据；六组多表包可一键加载事实表+维表并自动建模。字段、口径、关系与推荐分析见 [../../数据/README.md](../../数据/README.md)。

| 行业 | 文件 | 行数 | 关系 |
|---|---|---:|---|
| 商业 | `business_sales.csv` / `_dirty.csv` | 360 / 317 | — |
| 医药 | `medical_clinical.csv` | 220 | — |
| 互联网 | `internet_funnel.csv` | 500 | — |
| 零售 | `retail_sales.csv` + 门店/商品维表 | 720 + 20 | `store_id`/`product_id` |
| 零售脏数据 | `retail_sales_dirty.csv` | 280 | — |
| 医疗 | `healthcare_encounters.csv` + 科室 | 640 + 7 | `department_id` |
| SaaS | `saas_subscriptions.csv` + 套餐 | 916 + 5 | `plan_id` |
| 制造 | `manufacturing_batches.csv` + 产线/操作员 | 560 + 17 | `line_id`/`operator_id` |
| 财务 | `finance_transactions.csv` + 科目 | 900 + 10 | `account_id` |
| 营销 | `marketing_daily.csv` + 活动 | 365 + 12 | `campaign_id` |

生成：`../../数据/生成脚本/generate_samples.py`（基础包，seed 20251130）与 `../../数据/生成脚本/generate_industry_pack.py`（行业包，seed 20251201）。六组行业包自动关系推断匹配率均为 1.0。

---

## 6. 测试与重建

```bat
python -m unittest discover -s tests -v
python builder\build_template.py
python builder\inspect_template.py
```

当前回归 32 项，覆盖导入、清洗、透视、统计、优化、多表模型、P0 连接/映射/质量/报表、P1 指标/场景/治理、11 个行业样例/多表包、文档缺失错误处理与 Flask API。构建完成后会打印查询、模型、关系、度量、透视、切片器与 VBA 组件数量，并保存后重开验证。

---

## 7. 主题与扩展

主题文件在 `app/static/themes/*.json`，字段：

```json
{
  "name": "ocean",
  "bg": "#F5F7FB",
  "panel": "#FFFFFF",
  "text": "#172033",
  "muted": "#6D7890",
  "grid": "#E3E8F2",
  "accent": "#2F6BFF",
  "accent2": "#12B886",
  "palette": ["#2F6BFF", "#12B886", "#F59F00"],
  "font": "Microsoft YaHei"
}
```

新增主题后刷新页面即可在右上角切换；图表会用 `engine/charts.py` 的 `DEFAULT_THEME` / `theme_from_file` 同步换色。

新增统计方法：在 `engine/stats.py` 的 `STATS_METHODS` 注册参数与处理函数；新增优化模型：在 `engine/optimize.py` 的 `OPTIMIZE_MODELS` 注册。前端会自动读取目录。

---

## 8. 文档理解与 AI（可选）

不配置任何 key 时，「文档理解」使用本地检索：提取正文、页数、关键词、摘要，并按问题返回最相关的原文片段和页码。数据不会离开本机。

要启用生成式回答，设置 OpenAI 兼容接口的环境变量后重启：

```bat
set AI_BASE_URL=https://api.openai.com/v1
set AI_API_KEY=sk-...
set AI_MODEL=gpt-4o-mini
```

也兼容 `OPENAI_BASE_URL` / `OPENAI_API_KEY` / `OPENAI_MODEL`。页面右上角的模式标签会显示「AI 已接入」；接口失败时自动回退本地检索，并在答案中注明。

## 9. 已知边界

- 只保证 Microsoft Excel 365；WPS/Excel 2016 不保证数据模型透视与 VBA 行为。
- 模型表名由 Excel 自动生成（`查询`、`查询 1`…），模板已用字段字典与关系说明规避。
- 模板查询使用绝对路径；移动目录后需改查询或重建。
- 原生模板的 21 个统计方法是**方法与入口目录**；逐项计算在 Web 工作台完成。
- 不提供云端协作/账号体系；所有数据在本机 `../../数据/运行数据/`。
- 自动清洗是保守策略（不擅自填缺失、不自动缩尾），异常值与业务规则需人工确认。
