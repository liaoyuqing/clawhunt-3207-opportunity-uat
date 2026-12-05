#!/usr/bin/env python3
"""反向对照：先证明基线全绿，再逐条注入缺陷，证明断言真的会变红。

每个 mutation 都必须让 validate_uat 的至少一个检查项失败，且失败的检查项要落在预期集合里。
退出码：0 全部按预期变红；1 有 mutation 没被抓到（说明断言失效）；2 基线不绿。
"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))

import validate_uat as V  # noqa: E402

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8")
    except Exception:
        pass

# mutation -> 期望变红的检查项（任一命中即算抓到）
EXPECTED = {
    "industry_swap": "reason_trace",
    "capacity_drop": "reason_trace",
    "budget_drop": "reason_trace",
    "leadtime_slip": "reason_trace",
    "stale_evidence": "reason_trace",
    "drop_step": "case_coverage",
    "real_name": "real_entity_blacklist",
    "bad_phone": "fictional_data",
    "missing_trace": "trace_present",
}


def run(mutation: str | None) -> list[dict]:
    data = V.load_data()
    wb = V.load_workbook(V.XLSX)
    wv = V.load_workbook(V.XLSX, data_only=True)
    if mutation:
        V.apply_mutation(mutation, data, wb)
    return V.Checker(data, wb, wv).run()


def main() -> int:
    baseline = run(None)
    failed = [r for r in baseline if not r["ok"]]
    print(f"[baseline] {len(baseline) - len(failed)}/{len(baseline)} 通过")
    if failed:
        for item in failed:
            print(f"  FAIL {item['code']}: {item['detail']}")
        print("基线不绿，反向对照无意义")
        return 2

    bad = 0
    for mutation, expected in EXPECTED.items():
        results = run(mutation)
        reds = [r["code"] for r in results if not r["ok"]]
        caught = expected in reds
        print(f"[{'RED' if caught else 'MISS'}] {mutation}: 期望 {expected} 变红，实际变红 {reds or '无'}")
        if not caught:
            bad += 1
    print(f"\n结论：{len(EXPECTED) - bad}/{len(EXPECTED)} 个注入缺陷被断言抓到")
    return 0 if bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
