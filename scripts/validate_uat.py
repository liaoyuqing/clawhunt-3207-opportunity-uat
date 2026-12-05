#!/usr/bin/env python3
"""UAT 脚本自检器：把「验收标准」变成可执行的断言。

检查三类内容：
  A. 脚本结构：场景数、每场景用例数、执行记录列是否齐全；
  B. 推荐理由字段追溯：字段路径是否存在、evidence 是否等于字段实时值、理由是否随字段失效；
  C. 数据合规：虚构标记、真实主体名黑名单、证件/手机号/长十六进制串。

用法：
  python scripts/validate_uat.py                       # 校验 out/ 下的工作簿
  python scripts/validate_uat.py --json out/report.json
  python scripts/validate_uat.py --mutation industry_swap   # 反向对照：应报错
退出码：0 全部通过；1 存在失败；2 用法错误。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import yaml
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))

import render_reason  # noqa: E402

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8")
    except Exception:
        pass

XLSX = ROOT / "out" / "S4-UAT-004-opportunity-manager-UAT.xlsx"

EXPECTED_SHEETS = [
    "00-封面与说明", "01-执行说明", "02-场景清单", "03-UAT脚本",
    "04-推荐理由追溯矩阵", "05-字段追溯检查点", "06-数据-会员", "07-数据-需求",
    "08-数据-供给", "09-数据-推荐与理由快照", "10-数据合规核验",
    "11-执行记录", "12-缺陷与偏差记录", "13-超时与SLA规则",
]

REAL_COMPANY = [
    "腾讯", "阿里巴巴", "淘宝", "支付宝", "华为", "字节跳动", "抖音", "百度", "京东",
    "美团", "拼多多", "小米", "网易", "滴滴", "顺丰", "比亚迪", "宁德时代", "格力",
    "联想集团", "美的集团", "招商银行", "工商银行", "建设银行", "中国移动", "中国联通",
    "中石化", "中石油", "国家电网", "三一重工", "福耀", "海尔",
]
REAL_PERSON = [
    "马云", "马化腾", "李彦宏", "雷军", "刘强东", "任正非", "董明珠", "曹德旺",
    "王健林", "张一鸣", "丁磊", "周鸿祎",
]
PHONE_RE = re.compile(r"^000-0000-\d{4}$")
MOBILE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
ID_RE = re.compile(r"(?<!\d)\d{18}(?!\d)")
HEX40_RE = re.compile(r"(?<![0-9a-fA-F])[0-9a-fA-F]{40}(?![0-9a-fA-F])")
ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
FIELD_PATH_RE = re.compile(r"([a-z_]+)\.([a-z_]+)")

TABLES = ("demands", "supplies", "members")


def load_yaml(name: str) -> dict:
    with (ROOT / "data" / name).open(encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def load_data() -> dict:
    return {
        "fixtures": load_yaml("fixtures.yaml"),
        "reasons": load_yaml("reasons.yaml"),
        "scenarios": load_yaml("scenarios.yaml"),
        "checkpoints": load_yaml("checkpoints.yaml"),
        "schema": load_yaml("schema.yaml"),
    }


def rows_of(ws, header_row: int = 3) -> list[dict]:
    headers = [c.value for c in ws[header_row]]
    out = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if all(v in (None, "") for v in row):
            continue
        item = {}
        for idx, head in enumerate(headers):
            if head is None:
                continue
            item[str(head)] = row[idx] if idx < len(row) else None
        out.append(item)
    return out


def cell_texts(wb) -> list[tuple[str, str, str]]:
    items = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.strip():
                    items.append((ws.title, cell.coordinate, value))
    return items


def schema_of(data: dict, table: str) -> set[str]:
    rows = data["fixtures"][table]
    keys: set[str] = set()
    for row in rows:
        keys.update(row.keys())
    return keys


def resolve_path_ok(data: dict, path: str) -> bool:
    """字段路径必须可解析：数据集里真实存在，或在 data/schema.yaml 中登记为契约字段。"""
    if "." not in path:
        return False
    table, field = path.split(".", 1)
    contract = data["schema"]["tables"].get(table, {}).get("fields") or {}
    if field in contract:
        return True
    if table not in TABLES:
        return False
    return field in schema_of(data, table)


class Checker:
    def __init__(self, data: dict, wb, wv):
        self.data = data
        self.wb = wb
        self.wv = wv
        self.results: list[dict] = []

    def add(self, code: str, ok: bool, detail: str = "", **extra):
        item = {"code": code, "ok": bool(ok), "detail": detail}
        item.update(extra)
        self.results.append(item)
        return ok

    # ---------- A. 脚本结构 ----------
    def check_sheets(self):
        names = self.wb.sheetnames
        missing = [s for s in EXPECTED_SHEETS if s not in names]
        self.add("sheets_present", not missing, "缺少工作表: " + "、".join(missing) if missing else f"{len(names)} 个工作表齐全")

    def check_scenario_count(self):
        sc = self.data["scenarios"]["scenarios"]
        sheet_rows = [r for r in rows_of(self.wb["02-场景清单"])
                      if str(r.get("场景编号") or "").startswith("S")]
        ok = len(sc) >= 8 and len(sheet_rows) >= 8 and len(sheet_rows) == len(sc)
        self.add("scenario_count", ok,
                 f"场景数 data={len(sc)} sheet={len(sheet_rows)}，要求不少于 8")

    def check_case_coverage(self):
        data_steps = [(s["id"], step["id"]) for s in self.data["scenarios"]["scenarios"] for step in s["steps"]]
        cases = rows_of(self.wb["03-UAT脚本"])
        ids = [str(r.get("用例编号") or "").strip() for r in cases]
        per_scenario: dict[str, int] = {}
        for sid, _ in data_steps:
            per_scenario[sid] = per_scenario.get(sid, 0) + 1
        thin = [sid for sid, n in per_scenario.items() if n < 2]
        ok = (len(cases) == len(data_steps) and sorted(ids) == sorted(step for _, step in data_steps)
              and not thin)
        self.add("case_coverage", ok,
                 f"用例数 sheet={len(cases)} data={len(data_steps)}；每场景至少 2 条；用例过少场景={thin or '无'}")

    def check_case_fields(self):
        cases = rows_of(self.wb["03-UAT脚本"])
        required = ["用例编号", "场景编号", "前置数据", "操作步骤", "预期结果", "检查点"]
        problems = []
        for row in cases:
            for key in required:
                value = row.get(key)
                if value in (None, "", "—") and key != "检查点":
                    problems.append(f"{row.get('用例编号')}:{key} 为空")
            if not row.get("优先级"):
                problems.append(f"{row.get('用例编号')}:优先级 为空")
        self.add("case_required_fields", not problems, "; ".join(problems[:6]) or "必填列全部非空")

    def check_execution_columns(self):
        cases = rows_of(self.wb["03-UAT脚本"])
        headers = {str(c.value) for c in self.wb["03-UAT脚本"][3] if c.value}
        need = {"执行人", "执行日期", "测试环境版本号", "实测结果", "结论"}
        missing = need - headers
        exec_sheet = rows_of(self.wb["11-执行记录"])
        exec_headers = {str(c.value) for c in self.wb["11-执行记录"][3] if c.value}
        missing2 = {"执行人", "执行日期", "测试环境版本号"} - exec_headers
        sc_ids = {s["id"] for s in self.data["scenarios"]["scenarios"]}
        covered = {str(r.get("场景编号")) for r in exec_sheet} & sc_ids
        ok = not missing and not missing2 and len(cases) > 0 and covered == sc_ids
        self.add("execution_columns", ok,
                 f"03 缺列={sorted(missing) or '无'}；11 缺列={sorted(missing2) or '无'}；"
                 f"执行记录覆盖场景={len(covered)}/{len(sc_ids)}")

    # ---------- B. 字段追溯 ----------
    def check_trace_present(self):
        cps = {cp["id"]: cp for cp in self.data["checkpoints"]["checkpoints"]}
        cases = rows_of(self.wb["03-UAT脚本"])
        problems = []
        traced = 0
        for row in cases:
            refs = [x.strip() for x in str(row.get("检查点") or "").split("、") if x.strip() and x.strip() != "—"]
            trace_field = str(row.get("字段追溯（理由 ← 字段）") or "").strip()
            if not refs:
                continue
            trace_types = {cps[r]["kind"] for r in refs if r in cps}
            if "字段追溯" in trace_types:
                traced += 1
                if trace_field in ("", "—", "None"):
                    problems.append(f"{row.get('用例编号')}: 缺字段追溯")
                elif "←" not in trace_field:
                    problems.append(f"{row.get('用例编号')}: 追溯未使用 ← 标明来源")
                elif not FIELD_PATH_RE.findall(trace_field):
                    problems.append(f"{row.get('用例编号')}: 追溯未写明 表.字段")
        self.add("trace_present", not problems, "; ".join(problems[:6]) or f"{traced} 条用例带字段追溯")

    def check_trace_paths(self):
        bad = set()
        for cp in self.data["checkpoints"]["checkpoints"]:
            for path in cp["fields"]:
                if not resolve_path_ok(self.data, path):
                    bad.add(path)
        for spec in self.data["reasons"]["reasons"]:
            for path in spec["field_map"].values():
                if not resolve_path_ok(self.data, path):
                    bad.add(path)
        for sc in self.data["scenarios"]["scenarios"]:
            for step in sc["steps"]:
                for table, field in FIELD_PATH_RE.findall(step.get("trace") or ""):
                    if not resolve_path_ok(self.data, f"{table}.{field}"):
                        bad.add(f"{table}.{field}")
        self.add("trace_paths_resolve", not bad, "无法解析的字段路径: " + "、".join(sorted(bad)) if bad else "全部字段路径可在数据集中解析")

    def check_reason_matrix(self):
        spec_codes = {s["code"] for s in self.data["reasons"]["reasons"]}
        reg_codes = set(render_reason.RULE_REGISTRY)
        cp_codes = {cp["reason_code"] for cp in self.data["checkpoints"]["checkpoints"] if cp.get("reason_code") and cp["reason_code"] != "ALL"}
        unregistered = spec_codes - reg_codes
        uncovered = spec_codes - cp_codes
        self.add("reason_matrix_complete", not unregistered and not uncovered,
                 f"未实现判定={sorted(unregistered) or '无'}；无检查点覆盖={sorted(uncovered) or '无'}")

    def check_reasons(self):
        problems = []
        checked = 0
        for rec in self.data["fixtures"]["recommendations"]:
            results = render_reason.check_record(rec["id"], self.data)
            for item in results:
                checked += 1
                if not item["ok"]:
                    problems.append(f"{rec['id']}/{item['code']}: " + "|".join(item["problems"]))
        expected = sum(len(r["reasons"]) for r in self.data["fixtures"]["recommendations"])
        self.add("reason_trace", not problems and checked == expected,
                 "; ".join(problems[:4]) or f"{checked} 条理由 evidence 与字段实时值一致、判定式成立")

    def check_checkpoint_links(self):
        steps = {step["id"]: step for sc in self.data["scenarios"]["scenarios"] for step in sc["steps"]}
        cp_sheet = {str(r.get("检查点")): r for r in rows_of(self.wb["05-字段追溯检查点"])}
        problems = []
        for cp in self.data["checkpoints"]["checkpoints"]:
            if cp["id"] not in cp_sheet:
                problems.append(f"{cp['id']} 不在 05 表")
            if cp.get("scenario") == "ALL":
                continue
            for case_id in cp["cases"]:
                step = steps.get(case_id)
                if step is None:
                    problems.append(f"{cp['id']} 引用不存在的用例 {case_id}")
                elif cp["id"] not in (step.get("checks") or []):
                    problems.append(f"{case_id} 未声明检查点 {cp['id']}")
        for sc in self.data["scenarios"]["scenarios"]:
            for step in sc["steps"]:
                for ref in step.get("checks") or []:
                    if ref not in cp_sheet:
                        problems.append(f"{step['id']} 引用未定义的检查点 {ref}")
        self.add("checkpoint_links", not problems, "; ".join(problems[:6]) or "检查点与用例双向一致")

    # ---------- C. 数据合规 ----------
    def check_fictional(self):
        marker = self.data["fixtures"]["fictional_marker"]
        prefix = self.data["fixtures"]["contact_prefix"]
        problems = []
        members = {m["id"]: m for m in self.data["fixtures"]["members"]}
        for m in members.values():
            if marker not in m["name"]:
                problems.append(f"{m['id']}.name 缺虚构标记")
            if not m["contact"].startswith(prefix):
                problems.append(f"{m['id']}.contact 未使用样例命名")
            if not PHONE_RE.match(m["phone"]):
                problems.append(f"{m['id']}.phone 不在保留段")
            if not m["email"].endswith((".invalid", "example.com")):
                problems.append(f"{m['id']}.email 非保留域")
        for table in ("demands", "supplies", "recommendations", "opportunities"):
            for row in self.data["fixtures"][table]:
                org = row.get("org_id")
                if org and org not in members:
                    problems.append(f"{row['id']}: org_id={org} 不存在于会员表")
        for rec in self.data["fixtures"]["recommendations"]:
            if rec["demand_id"] not in {d["id"] for d in self.data["fixtures"]["demands"]}:
                problems.append(f"{rec['id']}: 需求不存在")
            if rec["supply_id"] not in {s["id"] for s in self.data["fixtures"]["supplies"]}:
                problems.append(f"{rec['id']}: 供给不存在")
        for d in self.data["fixtures"]["demands"]:
            if d["budget_cent"] is not None and not isinstance(d["budget_cent"], int):
                problems.append(f"{d['id']}: 预算不是整数分")
            for key in ("expected_delivery_date",):
                value = d.get(key)
                if value and not ISO_DATE_RE.match(str(value)):
                    problems.append(f"{d['id']}.{key} 非 ISO 日期")
        self.add("fictional_data", not problems, "; ".join(problems[:6]) or "会员名/联系人/电话/邮箱/关联键全部合规")

    def check_blacklist(self):
        hits = []
        # 先用内存中的数据（这样 --mutation 注入的缺陷也能被抓到），再叠加工作簿单元格
        texts = [(f"data/{name}", "-", json.dumps(self.data[name], ensure_ascii=False))
                 for name in ("fixtures", "reasons", "scenarios", "checkpoints", "schema")]
        texts += [(sheet, coord, text) for sheet, coord, text in cell_texts(self.wb)]
        for sheet, coord, text in texts:
            for word in REAL_COMPANY + REAL_PERSON:
                if word in text:
                    hits.append(f"{sheet}!{coord}: 命中 {word}")
            if MOBILE_RE.search(text):
                hits.append(f"{sheet}!{coord}: 出现真实手机号段")
            if ID_RE.search(text):
                hits.append(f"{sheet}!{coord}: 出现 18 位证件/信用代码")
            if HEX40_RE.search(text):
                hits.append(f"{sheet}!{coord}: 出现 40 位十六进制串")
        self.add("real_entity_blacklist", not hits, "; ".join(hits[:6]) or "0 命中")

    # ---------- D. 工作簿自身 ----------
    def check_formula_cache(self):
        formulas = []
        for ws in self.wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        formulas.append((ws.title, cell.coordinate))
        missing = [f"{s}!{c}" for s, c in formulas if self.wv[s][c].value is None]
        self.add("formula_cached", not missing,
                 f"未计算缓存的公式={missing[:6] or '无'}（共 {len(formulas)} 个公式）")

    def check_commands(self):
        missing = []
        for sheet, coord, text in cell_texts(self.wb):
            for target in re.findall(r"python (scripts/[A-Za-z0-9_]+\.py)", text):
                if not (ROOT / target).exists():
                    missing.append(f"{sheet}!{coord}: {target}")
        self.add("command_targets_exist", not missing, "; ".join(missing[:6]) or "脚本内引用的命令目标均存在")

    def run(self):
        self.check_sheets()
        self.check_scenario_count()
        self.check_case_coverage()
        self.check_case_fields()
        self.check_execution_columns()
        self.check_trace_present()
        self.check_trace_paths()
        self.check_reason_matrix()
        self.check_reasons()
        self.check_checkpoint_links()
        self.check_fictional()
        self.check_blacklist()
        self.check_formula_cache()
        self.check_commands()
        return self.results


def apply_mutation(name: str, data: dict, wb):
    fx = data["fixtures"]
    supplies = {s["id"]: s for s in fx["supplies"]}
    demands = {d["id"]: d for d in fx["demands"]}
    if name == "industry_swap":
        supplies["SUP-001"]["industry_code"] = "工业软件"
    elif name == "capacity_drop":
        supplies["SUP-001"]["capacity_per_month"] = 500
    elif name == "budget_drop":
        demands["D-001"]["budget_cent"] = 100000
    elif name == "leadtime_slip":
        supplies["SUP-001"]["available_from"] = "2026-04-15"
    elif name == "stale_evidence":
        for rec in fx["recommendations"]:
            for reason in rec["reasons"]:
                if rec["id"] == "R-001" and reason["code"] == "MR-01":
                    reason["evidence"]["supplies.industry_code"] = "工业软件"
    elif name == "drop_step":
        for sc in data["scenarios"]["scenarios"]:
            if sc["id"] == "S06":
                sc["steps"] = [s for s in sc["steps"] if s["id"] != "S06-05"]
    elif name == "real_name":
        fx["members"][0]["name"] = "华为技术（样例）"
    elif name == "bad_phone":
        fx["members"][0]["phone"] = "13912345678"
    elif name == "missing_trace":
        ws = wb["03-UAT脚本"]
        for row in range(4, ws.max_row + 1):
            if ws.cell(row=row, column=1).value == "S05-03":
                ws.cell(row=row, column=9, value="—")
                break
    else:
        raise SystemExit(f"未知 mutation: {name}")


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="UAT 脚本自检")
    parser.add_argument("--json", help="输出 JSON 报告路径")
    parser.add_argument("--mutation", help="注入一处缺陷做反向对照")
    parser.add_argument("--skip-cache-check", action="store_true",
                        help="未安装 LibreOffice 时跳过公式缓存检查")
    args = parser.parse_args(argv)

    if not XLSX.exists():
        print(f"[FAIL] workbook_missing: {XLSX}", file=sys.stderr)
        return 2

    data = load_data()
    wb = load_workbook(XLSX)
    wv = load_workbook(XLSX, data_only=True)
    if args.mutation:
        apply_mutation(args.mutation, data, wb)

    checker = Checker(data, wb, wv)
    results = [r for r in checker.run()
               if not (args.skip_cache_check and r["code"] == "formula_cached")]
    failed = [r for r in results if not r["ok"]]
    for item in results:
        print(f"[{'PASS' if item['ok'] else 'FAIL'}] {item['code']}: {item['detail']}")

    ac = {
        "AC1_scenarios_at_least_8": next(r["ok"] for r in results if r["code"] == "scenario_count"),
        "AC2_reason_traceable": all(r["ok"] for r in results
                                    if r["code"] in {"trace_present", "trace_paths_resolve", "reason_matrix_complete",
                                                     "reason_trace", "checkpoint_links"}),
        "AC3_fictional_only": all(r["ok"] for r in results
                                  if r["code"] in {"fictional_data", "real_entity_blacklist"}),
    }
    report = {
        "ok": not failed,
        "mutation": args.mutation,
        "checks_total": len(results),
        "checks_failed": len(failed),
        "failed_codes": [r["code"] for r in failed],
        "acceptance_criteria": ac,
        "checks": results,
    }
    print("\n验收标准：AC1=%s AC2=%s AC3=%s" % (ac["AC3_fictional_only"], ac["AC2_reason_traceable"], ac["AC1_scenarios_at_least_8"]))
    print("结论：%s（%d/%d 项通过）" % ("PASS" if not failed else "FAIL",
                                     len(results) - len(failed), len(results)))
    if args.json:
        path = Path(args.json)
        if not path.is_absolute():
            path = ROOT / path
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
