# 行业样例数据包

全部数据由 `数据/生成脚本/generate_industry_pack.py` 合成，固定随机种子 `20251201`，不含真实企业或个人数据。适合用于导入、清洗、透视、多表模型、统计、优化、P0 质量规则与 P1 指标/场景演示。

## 一键使用

Web/桌面工作台 →「数据导入」→ 右侧「行业样例」：单表卡直接打开数据，六组“多表包”卡会加载事实表+维表、自动推断关系并跳到「多表模型」页。

API：

```http
POST /api/sample {"file":"business_sales.csv"}
POST /api/sample/pack {"pack":"retail"}
```

多表自动建模也可手动走：

```text
POST /api/model/upload   files=retail_sales.csv, retail_stores.csv, retail_products.csv
POST /api/model/auto     {"tables":[{"id":"...","name":"retail_sales"}, ...]}
```

## 样例清单

| 行业 | 事实表 | 行数 | 维表 | 关系键 | 推荐分析 |
|---|---|---:|---|---|---|
| 零售 | `retail_sales.csv` | 720 | `retail_stores.csv`(8)、`retail_products.csv`(12) | `store_id`、`product_id` | 区域×渠道销售、门店/商品毛利、客单价 |
| 零售-脏数据 | `retail_sales_dirty.csv` | 280 | — | — | 重复、空格、文本价格、日期混杂、异常值清洗 |
| 医疗 | `healthcare_encounters.csv` | 640 | `healthcare_departments.csv`(7) | `department_id` | 科室住院日/费用、再入院、满意度 |
| SaaS | `saas_subscriptions.csv` | 916 | `saas_plans.csv`(5) | `plan_id` | MRR 趋势、套餐/区域流失、工单 |
| 制造 | `manufacturing_batches.csv` | 560 | `manufacturing_lines.csv`(5)、`manufacturing_operators.csv`(12) | `line_id`、`operator_id` | 良率/缺陷、班次、停机与能耗 |
| 财务 | `finance_transactions.csv` | 900 | `finance_accounts.csv`(10) | `account_id` | 部门收入成本、预算执行、异常大额 |
| 营销 | `marketing_daily.csv` | 365 | `marketing_campaigns.csv`(12) | `campaign_id` | 渠道 ROI、转化漏斗、月度趋势 |

原有基础样例仍保留：

- `business_sales.csv` 360 行、`business_sales_dirty.csv` 317 行
- `medical_clinical.csv` 220 行
- `internet_funnel.csv` 500 行

## 字段与口径

- 金额单位统一为人民币元；比率字段均为百分比数值（如 `34.5` 表示 34.5%）。
- 日期为 ISO `YYYY-MM-DD`；脏数据版本故意混入多种日期写法。
- 主键列名统一为 `<实体>_id`，便于 `infer_relationships` 自动识别。
- `industry_pack.json` 保存行业、表角色、行数、键与推荐分析，可被脚本或 UI 读取。
- 关系推断规则：同名 `id/_id/_key/_code`，一端唯一率 ≥ 0.98、另一端覆盖率 ≥ 0.5；实测六组关系匹配率均为 1.0。

## 重新生成

```bat
python 数据\生成脚本\generate_industry_pack.py
```

脚本会覆盖 `数据/样例数据/` 下同名文件；修改行数/行业后同步更新 `软件/源码/app/server.py` 的 `SAMPLES` 与 `industry_pack.json`。

## 已知边界

- 这是演示数据，不覆盖真实世界的极端缺失、复杂编码与多语言；做数据质量演示时优先用 `retail_sales_dirty.csv`。
- 医疗数据没有真实患者、诊断或药品字段，不能用于临床结论。
- 合成数据的关系是刻意构造的；真实项目仍需人工确认主键、粒度和多对多关系。
