# S4-UAT-004 商机经理岗位 UAT 脚本

会员空间平台「商机经理」岗位的 UAT（用户验收测试）交付包：一份可直接执行的 Excel 脚本、一套全虚构数据集、以及能自动复算脚本有效性的生成器与自检器。

本包回答三个问题：

1. 商机经理从「审核会员需求」走到「结项」要测哪些场景，每步点哪里、看到什么；
2. 推荐理由里的每一句话能不能追回到具体字段（不是"看起来匹配"，是 `match_reason ← supply_type / industry_code / region_code`）；
3. 脚本本身有没有偷懒——场景数够不够、字段追溯写没写、数据集里有没有混进真实主体。

## 产物

| 文件 | 说明 |
| --- | --- |
| `out/S4-UAT-004-opportunity-manager-UAT.xlsx` | 交付物本体，14 个工作表（封面与说明、执行说明、场景清单、UAT 脚本、推荐理由追溯矩阵、字段追溯检查点、会员/需求/供给夹具、推荐快照、合规核验、执行记录、缺陷记录、SLA 规则） |
| `out/validate-report.json` | 自检机器可读报告（14 项检查逐条结果 + AC1/AC2/AC3 结论） |
| `out/build-stats.json` | 生成统计（场景数、用例数、检查点数、理由条数、字段路径数） |
| `evidence/` | 实测日志：自检输出、反向对照、单元测试、工作簿首屏、理由矩阵一致性 |

## 需求与验收

| AC | 要求 | 本包如何满足 | 机器判据 |
| --- | --- | --- | --- |
| AC1 | 场景不少于 8 个 | 11 个场景 / 63 条用例，覆盖审核、退回、并发幂等、权限、推荐理由追溯、反向对照、采纳与话术、线下对接、洽谈纪要、结项、超时提醒 | `scenario_count`、`case_coverage`、`case_required_fields` |
| AC2 | 推荐理由可追溯到字段的检查点写在脚本中 | 8 类理由码 `MR-01..MR-08` 绑定 16 个检查点 `CP-01..CP-16`；04 表给出「理由码 → 占位符 ← 表.字段 → 可执行判定式」；09 表逐条理由列出「来源字段 / 字段实时值 / evidence 快照 / 一致性」；03 表把「理由 ← 表.字段（取值）」写进用例步骤 | `trace_present`、`trace_paths_resolve`、`reason_matrix_complete`、`reason_trace`、`checkpoint_links` |
| AC3 | 全部使用虚构数据 | 4 家会员统一「（样例）」后缀 + `000-0000-000N` 电话 + `@example.invalid` 邮箱；脚本与夹具经真实主体黑名单扫描 | `fictional_data`、`real_entity_blacklist` |

## 快速开始

```bash
python -m pip install -r requirements.txt

# 1) 重新生成工作簿
python scripts/build_uat.py

# 2) 自检（结构 + 字段追溯 + 虚构数据 + 公式缓存）
python scripts/validate_uat.py

# 3) 反向对照：注入 9 种缺陷，证明断言有牙齿
python scripts/negative_control.py

# 4) 单元测试（脚本结构 / 理由复算 / 状态机边界 / 断言有效性）
python -m unittest discover -s tests -v
```

Windows 控制台默认 GBK，运行前设 `set PYTHONIOENCODING=utf-8`（PowerShell 为 `$env:PYTHONIOENCODING='utf-8'`），否则中文输出会折行。

## 目录结构

```
scripts/build_uat.py        生成 14 表工作簿，写入统计公式、数据有效性、自动筛选
scripts/render_reason.py    理由码判定式注册表 + 模板渲染 + 快照一致性复算
scripts/validate_uat.py     14 项结构与内容检查，支持 --json 与 --mutation
scripts/negative_control.py 基线绿 → 逐一注入缺陷 → 断言必须变红
scripts/uat_stub.py         判定桩：把「预期结果」写成可执行的状态机
scripts/refresh.py          一键 build → 固化公式缓存 → validate
data/fixtures.yaml        会员 / 需求 / 供给 / 推荐 / 商机 / SLA 全虚构数据集
data/reasons.yaml         8 类推荐理由：权重、模板、占位符、判定式
data/checkpoints.yaml     16 个检查点：字段、预期、判据方法、失败长相
data/scenarios.yaml       11 个场景 63 条用例
data/schema.yaml          契约字段登记（解释器只认数据集字段或此处登记的字段）
tests/test_uat_pack.py    25 个单元测试
```

## 推荐理由怎么追溯

每条推荐理由由「理由码 → 判定式 → 占位符 → 字段」四段组成，任何一段断了都会被自检抓出来：

| 理由码 | 含义 | 权重 | 判定式 | 来源字段 |
| --- | --- | --- | --- | --- |
| MR-01 | 行业相同 | 30 | `demands.industry_code == supplies.industry_code` | `demands.industry_code`、`supplies.industry_code` |
| MR-02 | 服务区域覆盖 | 15 | `demands.region_code ∈ supplies.service_regions` | `demands.region_code`、`supplies.service_regions` |
| MR-03 | 供给要素匹配 | 15 | `demands.demand_type == supplies.supply_type` | `demands.demand_type`、`supplies.supply_type` |
| MR-04 | 月产能足够 | 12 | `supplies.capacity_per_month >= demands.expected_capacity` | `supplies.capacity_per_month`、`demands.expected_capacity` |
| MR-05 | 资质齐备 | 8 | `demands.required_tag ∈ members.verified_tags` | `demands.required_tag`、`members.verified_tags` |
| MR-06 | 交付期可覆盖 | 10 | `supplies.available_from <= demands.expected_delivery_date` | `supplies.available_from`、`demands.expected_delivery_date` |
| MR-07 | 预算落在报价区间 | 10 | `price_min_cent <= budget_cent <= price_max_cent` | `supplies.price_min_cent`、`supplies.price_max_cent`、`demands.budget_cent` |
| MR-08 | 历史成交 | 5 | `supplies.history_deal_count >= 1` | `supplies.history_deal_count` |

`render_reason.check_record()` 对每条理由做四件事：理由码在注册表里；声明的 `fields` 与模板占位符一一对应；`evidence` 快照与数据集当前值一致（不一致即 `evidence_mismatch`）；判定式在数据集上真的成立。四件事全过才算「可追溯」。

## 虚构数据

- 4 家会员全部带「（样例）」后缀，联系人统一「样例联系人-甲/乙/丙/丁」；
- 电话固定 `000-0000-000N`，邮箱域名 `.invalid`（RFC 2606 保留，永远不会解析）；
- 需求、报价、产能、日期均为构造值，不对应任何真实企业或真实订单；
- `real_entity_blacklist` 与 `fictional_data` 两项检查会同时扫数据集与工作簿单元格。

## 已知限制

- `scripts/uat_stub.py` 是判定桩，不是被测系统：它把脚本里的「预期结果」写成了可执行状态机，用来验证预期本身自洽（例如重复采纳必须 409、未复核不许发送），不能替代真实环境的联调；
- 工作簿的统计公式依赖 Excel 打开时重算；无 LibreOffice 的环境下自检会跳过缓存检查（`--skip-cache-check`），公式仍在，只是单元格没有缓存值；
- 超时提醒场景（S11）的时间推进以数据集里的 SLA 参数计算，未接入真实定时任务；
- 场景只覆盖需求侧商机经理岗位，供给方与平台运营侧另有工单。
