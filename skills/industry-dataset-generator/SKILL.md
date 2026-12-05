---
name: industry-dataset-generator
description: 为 DataForge/Excel 工作台生成可复用的多行业合成数据集：零售、医疗、SaaS、制造、财务、营销；包含事实表/维表、统一主键、脏数据版本、行业分析场景与元数据。当需要补样例库、演示透视/多表模型/质量规则/P1 指标，或没有真实数据但要做验收时使用。
---

# Industry Dataset Generator

## 何时使用

- 需要给 DataForge 增加行业样例，或演示多表关系、数据质量、P0/P1 流水线。
- 手里没有真实数据，但需要可重复、无隐私风险的验收数据。
- 要测试脏数据清洗、日期/金额类型转换、异常值与重复。
- 要给客户做行业 Demo，希望 10 分钟内导入并得到有意义的透视/图表。

不用于：生成真实患者/客户信息、伪造可对外发布的统计结论、替代真实业务抽样。

## 数据设计原则

1. **合成且可重复**：固定 seed；所有列由规则生成；不使用真实姓名、电话、身份证、邮箱。
2. **事实 + 维表**：事实表放业务事件（订单、就诊、批次、流水、投放），维表放实体属性；主键统一 `<entity>_id`。
3. **粒度明确**：一行代表什么必须写进 `industry_pack.json` 和 README。
4. **关系可推断**：事实表外键与维表主键同名；维表主键唯一率 100%；事实表覆盖率 ≥ 95%。
5. **指标可算**：至少包含金额/数量/日期/分类/一个比率或派生字段，保证透视、统计、P1 指标有字段可用。
6. **脏数据单独文件**：不要污染干净事实表；脏数据版本命名 `<name>_dirty.csv`，保留 200–500 行。
7. **行业口径合理**：金额单位、比率格式、日期格式在 README 写清；不要混用百分比 0–1 与 0–100。

## 目录与元数据

```text
samples/
  generate_industry_pack.py
  README.md
  data/
    retail_sales.csv
    retail_stores.csv
    retail_products.csv
    retail_sales_dirty.csv
    industry_pack.json
```

`industry_pack.json` 每个行业包含：

```json
{"id":"retail","label":"零售门店","industry":"零售",
 "description":"...","tables":[
   {"file":"retail_sales.csv","role":"fact","rows":720,"keys":["store_id","product_id"]},
   {"file":"retail_stores.csv","role":"dimension","rows":8,"key":"store_id"}
 ],
 "analyses":["区域×渠道销售透视","门店坪效/客单价"]}
```

## 生成流程

1. 在 `samples/generate_industry_pack.py` 里用 `numpy.random.default_rng(SEED)`，不要用全局随机。
2. 先造维表（8–15 行），再造事实表（300–1000 行）；事实表外键从维表主键采样。
3. 金额用 `unit_price * units * (1-discount)` 生成，成本和利润保持可解释关系；日期覆盖 6–12 个月。
4. 造少量业务异常（退款、缺货、异常大额、满意度低），但不要破坏主键/关系。
5. 脏数据版本只对干净事实表做变换：重复 3–5 行、首尾空格、日期混格式、金额加“元”/千分位、少量缺失和异常值。
6. 重新生成后更新 `industry_pack.json`、`samples/README.md` 和 `app/server.py` 的 `SAMPLES`。
7. 不要把生成文件放进 `workspace/`；`workspace/` 是运行时缓存。

## 验证

```bat
cd /d <克隆目录>
python samples\generate_industry_pack.py
python -m unittest tests.test_engine -q
```

关系与口径抽检：

```python
import pandas as pd
from engine.modeling import infer_relationships
tables = {n: pd.read_csv(f"samples/data/{n}") for n in
          ["retail_sales.csv", "retail_stores.csv", "retail_products.csv"]}
rels, base = infer_relationships(tables)
print(base, rels)   # 期望 2 条、match_rate=1.0
```

验收标准：

- 事实表行数、维表行数与元数据一致；主键无重复；关系匹配率 ≥ 0.98。
- 干净样例质量分 ≥ 99；脏数据质量分明显更低且能触发清洗步骤。
- `POST /api/sample` 能加载；多表能通过 `/api/model/auto` 生成连接结果；P1 指标能算出至少 3 个值。
- README 的行业口径、单位、日期、主键与实际文件一致。

## 现有样例

六组行业包：零售（含脏数据）、医疗、SaaS、制造、财务、营销；加原有商业、医药临床、互联网漏斗，共 11 个 UI 样例。详见 `samples/README.md`。

## 排错

- 关系推断不到：检查外键是否同名、维表主键是否唯一、事实表覆盖率是否 ≥ 0.5。
- P1 指标算不出：检查字段名是否匹配指标公式（如 `revenue`、`cost`、`order_id`），或先在「字段契约」做映射。
- 日期被当文本：生成时用 ISO 日期，或在清洗页把列转 datetime；pandas 3.0 文本 dtype 用 `is_text_series` 判断。
- 透视数值为空：确认数值列没有混入“元”/千分位；必要时在清洗配置加 `type_convert`。
