#!/usr/bin/env python3
"""推荐理由字段追溯复算器。

用途：把「推荐理由」从写死的文案变成可复算的字段推导。
对每条理由做三件事：
  1) 按 fields 把占位符解析为 表.字段 的实时取值；
  2) 用 RULE_REGISTRY 里的判定式重新判断该理由是否成立；
  3) 把解析值套进模板，检查文本确实包含字段取值、且与落库 evidence 快照完全一致。

退出码：0 全部通过；1 存在失败；2 用法错误。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8")
    except Exception:
        pass


def load_yaml(name: str) -> dict:
    with (ROOT / "data" / name).open(encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def load_all() -> dict:
    fixtures = load_yaml("fixtures.yaml")
    return {
        "fixtures": fixtures,
        "reasons": load_yaml("reasons.yaml"),
        "scenarios": load_yaml("scenarios.yaml"),
        "checkpoints": load_yaml("checkpoints.yaml"),
    }


def index(rows: list, key: str = "id") -> dict:
    return {row[key]: row for row in rows}


def matrix_index(data: dict) -> dict:
    """理由矩阵以 code 为主键。"""
    return index(data["reasons"]["reasons"], "code")


def fmt(value) -> str:
    """统一取值格式化，落库快照与实时解析必须共用这一个函数。"""
    if value is None:
        return ""
    if isinstance(value, list):
        return "、".join(fmt(v) for v in value)
    if isinstance(value, bool):
        return "true" if value else "false"
    return str(value).strip()


def resolve(fixtures: dict, demand: dict, supply: dict, path: str):
    """解析 表.字段：demands/supplies/members 三张表，members 取供给方所属会员。"""
    if "." not in path:
        raise KeyError(f"字段路径缺少表名前缀: {path}")
    table, field = path.split(".", 1)
    if table == "demands":
        row = demand
    elif table == "supplies":
        row = supply
    elif table == "members":
        members = index(fixtures["members"])
        row = members.get(supply.get("org_id"))
        if row is None:
            raise KeyError(f"供给方 {supply.get('id')} 的 org_id={supply.get('org_id')} 不存在于 members")
    else:
        raise KeyError(f"未知表名: {table}")
    if field not in row:
        raise KeyError(f"字段不存在: {path}")
    return row[field]


def _date_ok(value) -> bool:
    return bool(value)


def rule_mr_01(d, s):
    return bool(d["industry_code"]) and d["industry_code"] == s["industry_code"]


def rule_mr_02(d, s):
    regions = s.get("service_regions") or []
    return bool(d["region_code"]) and d["region_code"] in regions


def rule_mr_03(d, s):
    return bool(d["demand_type"]) and d["demand_type"] == s["supply_type"]


def rule_mr_04(d, s):
    need = d.get("expected_capacity")
    cap = s.get("capacity_per_month")
    return need is not None and cap is not None and cap >= need


def rule_mr_05(d, s, m):
    tags = m.get("verified_tags") or []
    return bool(d.get("required_tag")) and d["required_tag"] in tags


def rule_mr_06(d, s):
    return _date_ok(s.get("available_from")) and _date_ok(d.get("expected_delivery_date")) and \
        fmt(s["available_from"]) <= fmt(d["expected_delivery_date"])


def rule_mr_07(d, s):
    budget = d.get("budget_cent")
    low = s.get("price_min_cent")
    high = s.get("price_max_cent")
    return budget is not None and low is not None and high is not None and low <= budget <= high


def rule_mr_08(d, s):
    deals = s.get("history_deal_count")
    return deals is not None and deals >= 1


# 判定式与 data/reasons.yaml 的 code 一一对应，缺一即校验失败。
RULE_REGISTRY = {
    "MR-01": rule_mr_01,
    "MR-02": rule_mr_02,
    "MR-03": rule_mr_03,
    "MR-04": rule_mr_04,
    "MR-05": rule_mr_05,
    "MR-06": rule_mr_06,
    "MR-07": rule_mr_07,
    "MR-08": rule_mr_08,
}


def rule_passes(code: str, data: dict, demand: dict, supply: dict) -> bool:
    fn = RULE_REGISTRY.get(code)
    if fn is None:
        raise KeyError(f"未实现的理由判定: {code}")
    members = index(data["fixtures"]["members"])[supply["org_id"]]
    if code == "MR-05":
        return bool(fn(demand, supply, members))
    return bool(fn(demand, supply))


def render(code: str, data: dict, demand: dict, supply: dict) -> str:
    matrix = matrix_index(data)
    spec = matrix[code]
    values = {}
    for slot, path in spec["field_map"].items():
        values[slot] = fmt(resolve(data["fixtures"], demand, supply, path))
    return spec["template"].format(**values)


def check_reason(rec: dict, reason: dict, data: dict) -> dict:
    """单条理由的复算：字段齐全 -> 规则成立 -> 证据一致 -> 文案含值。"""
    code = reason["code"]
    problems: list = []
    matrix = matrix_index(data)
    if code not in matrix:
        return {"code": code, "ok": False, "problems": [f"matrix_missing:{code}"]}
    spec = matrix[code]
    demand = index(data["fixtures"]["demands"]).get(rec["demand_id"])
    supply = index(data["fixtures"]["supplies"]).get(rec["supply_id"])
    if demand is None or supply is None:
        return {"code": code, "ok": False, "problems": [
            f"record_missing:demand={rec['demand_id']},supply={rec['supply_id']}"]}

    declared = list(reason.get("fields") or [])
    expected_fields = sorted(set(spec["field_map"].values()))
    if sorted(set(declared)) != expected_fields:
        problems.append("fields_mismatch:" + ",".join(sorted(set(expected_fields) - set(declared))))

    evidence = reason.get("evidence") or {}
    resolved = {}
    for path in declared:
        try:
            resolved[path] = fmt(resolve(data["fixtures"], demand, supply, path))
        except KeyError as exc:
            problems.append(f"unresolved_field:{path}:{exc}")

    for path, value in resolved.items():
        if evidence.get(path) != value:
            problems.append(f"evidence_mismatch:{path}:stored={evidence.get(path)!r}:actual={value!r}")

    try:
        if not rule_passes(code, data, demand, supply):
            problems.append(f"rule_failed:{code}")
    except KeyError as exc:
        problems.append(f"rule_error:{exc}")

    text = render(code, data, demand, supply)
    for slot, path in spec["field_map"].items():
        value = resolved.get(path)
        if value and value not in text:
            problems.append(f"text_missing_value:{path}")
    if "{" in text or "}" in text:
        problems.append(f"template_unfilled:{code}")

    return {"code": code, "ok": not problems, "problems": problems,
            "rendered": text, "fields": declared, "evidence": resolved}


def check_record(rec_id: str, data: dict) -> list:
    rec = index(data["fixtures"]["recommendations"]).get(rec_id)
    if rec is None:
        return [{"code": rec_id, "ok": False, "problems": [f"recommendation_missing:{rec_id}"]}]
    return [check_reason(rec, reason, data) for reason in rec["reasons"]]


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="推荐理由字段追溯复算")
    parser.add_argument("--rec", help="推荐记录编号，如 R-001")
    parser.add_argument("--code", help="理由码，如 MR-01；省略表示该推荐的全部理由")
    parser.add_argument("--assert", dest="do_assert", action="store_true", help="有失败时以 1 退出")
    parser.add_argument("--json", help="把结果写入指定 JSON 文件")
    args = parser.parse_args(argv)

    data = load_all()
    rec_id = args.rec or "R-001"
    results = check_record(rec_id, data)
    if args.code:
        results = [r for r in results if r["code"] == args.code]
        if not results:
            print(f"[FAIL] {rec_id} 不存在理由 {args.code}", file=sys.stderr)
            return 1

    ok = all(r["ok"] for r in results)
    for r in results:
        mark = "PASS" if r["ok"] else "FAIL"
        print(f"[{mark}] {rec_id}/{r['code']} {r.get('rendered', '')}")
        for problem in r.get("problems", []):
            print(f"        - {problem}")

    report = {"rec": rec_id, "ok": ok, "checked": len(results),
              "results": [{k: v for k, v in r.items() if k != "rendered"} for r in results]}
    if args.json:
        Path(args.json).parent.mkdir(parents=True, exist_ok=True)
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    if args.do_assert and not ok:
        return 1
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
