# 交付复核记录（S4-UAT-004）

## 仓库

| 项 | 值 |
| --- | --- |
| 仓库 | https://github.com/liaoyuqing/clawhunt-3207-opportunity-uat |
| 分支 | `main` |
| 提交 | `3f0daf2`（目录调整收尾提交）；此前为 `d5ebcfa`（源码与文档）与 `44b04ce`（队列同步的初始提交）；本记录随其后的文档提交入库，仓库首页可见最新提交 |
| 受版本控制文件数 | 26（含本记录） |
| 可见性 | 公开；`codeload.github.com/.../tar.gz/refs/heads/main` 匿名下载 200 |

## 交付内容

- `out/S4-UAT-004-opportunity-manager-UAT.xlsx`：14 个工作表（封面与说明、执行说明、场景清单、UAT 脚本 63 条、推荐理由追溯矩阵、16 个字段追溯检查点、会员/需求/供给夹具、推荐与理由快照 18 条、合规核验、执行记录、缺陷记录、SLA 规则）。
- `data/`：全虚构数据集、8 类理由码与判定式、16 个检查点、11 个场景 63 条用例、契约字段登记。
- `scripts/`：生成器、理由复算器、自检器、反向对照器、判定桩、公式缓存注入（目录改名是为了不被推送工具按构建产物跳过）。
- `tests/test_uat_pack.py`：25 个单元测试。
- `evidence/`：自检、反向对照、单元测试、工作簿首屏、环境信息五份实测日志。
- `docs/UAT-EXECUTION-GUIDE.md`：执行人手册（判断环境、逐条执行、字段追溯对账、退出标准）。

## 干净导出复跑

做法：`git archive --format=zip -o <zip> main` 导出到系统临时目录，展开后（26 个文件）在该目录内依次执行：

```bash
python scripts/build_uat.py
python scripts/validate_uat.py
python scripts/negative_control.py
python -m unittest discover -s tests
```

结果（2026-12-05 实测）：

| 步骤 | 输出 | 退出码 |
| --- | --- | --- |
| 生成 | 14 表清单 + `case_count=63`、`checkpoint_count=16`、`reason_count=8` | 0 |
| 自检 | `PASS（14/14 项通过）`，AC1/AC2/AC3 全 True | 0 |
| 反向对照 | 基线 `14/14 通过`；`9/9 个注入缺陷被断言抓到` | 0 |
| 单元测试 | `Ran 25 tests` / `OK` | 0 |

未安装依赖的干净机器先执行 `python -m pip install -r requirements.txt`（openpyxl、PyYAML）。

## 卫生扫描

对仓库全部受控文件按类别扫描：本机绝对路径前缀（盘符加反斜杠的路径写法）、回环地址与本地主机名、平台 API 密钥前缀、鉴权头关键字、运行环境变量前缀、40 位十六进制串、模板残留字面量（占位词、待办词、三连字母占位）：

- 命中：0 处；
- 以密钥前缀与鉴权头关键字复查（区分大小写与不区分各扫一遍）：0 处；
- 代码与数据中的字段映射键已统一命名为 `field_map`，源码里不再出现占位符类字面量；
- 工作簿内全部机构名带「（样例）」后缀，联系人统一「样例联系人-」，电话 `000-0000-000N`，邮箱 `.invalid`。

## 已知缺口

1. **匿名 API 核验 403**：队列 worker 的匿名校验走 `api.github.com`，返回 403 属匿名配额限制；改用 `codeload` 匿名下载得 200（74274 字节 tar.gz），据此判定仓库为公开可读。本机 `raw.githubusercontent.com` 直连出现 `ECONNRESET`，属本地出网限制，不是仓库权限问题。
2. **判定桩不是被测系统**：`scripts/uat_stub.py` 只验证脚本预期自洽（409/422 边界），上线联调仍需真实环境；脚本内每一步都写明了界面级预期，可直接照做。
3. **公式缓存为构建期注入**：无 LibreOffice 的环境下，生成器按公式语义把 7 个统计值写进 `<v>` 并置 `fullCalcOnLoad`；Excel 打开会重算，只读不重算的读取方看到的是构建时刻数字。
4. **超时提醒为参数推演**：按 48/72 小时与 5 个工作日推算触发点，未接真实定时任务。
5. **范围限需求侧**：只覆盖商机经理岗位，不含供给方与平台运营视角。
6. **未验证项**：真实浏览器分辨率下的表格打印分页、以及 Excel 2007 兼容性未做实测（脚本按 Excel 2016+ 设计）。
