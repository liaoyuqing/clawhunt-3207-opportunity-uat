#!/usr/bin/env python3
"""导出工作簿关键内容，供 evidence/ 留存（只读，不改文件）。"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import validate_uat as V  # noqa: E402


def main() -> int:
    wb = V.load_workbook(V.XLSX)
    print("== 工作表清单（表名 / 行数 / 列数）==")
    for name in wb.sheetnames:
        ws = wb[name]
        print(f"{name}\t{ws.max_row}\t{ws.max_column}")

    ws = wb["03-UAT脚本"]
    print("\n== 03-UAT脚本 表头 ==")
    print(" | ".join(str(c.value) for c in ws[3]))
    print("\n== 03-UAT脚本 前 3 条用例 ==")
    for row in ws.iter_rows(min_row=4, max_row=6, values_only=True):
        print(f"[{row[0]}] {row[1]} {row[2]}（{row[3]} / {row[4]}）")
        print(f"  步骤: {row[6]}")
        print(f"  预期: {row[7]}")
        print(f"  追溯: {row[8]}")
        print(f"  检查点: {row[9]}")

    ws = wb["04-推荐理由追溯矩阵"]
    print("\n== 04-推荐理由追溯矩阵（理由码 → 判定式 → 字段）==")
    for row in ws.iter_rows(min_row=4, values_only=True):
        if row[0] is None:
            continue
        print(f"{row[0]} | 权重 {row[2]} | {row[4]} | 检查点 {row[8]}")

    ws = wb["09-数据-推荐与理由快照"]
    print("\n== 09-推荐与理由快照（逐条理由对账）==")
    print(" | ".join(str(c.value) for c in ws[3]))
    for row in ws.iter_rows(min_row=4, values_only=True):
        if row[5] is None:
            continue
        head = row[0] or "↳"
        print(f"{head} | {row[1] or ''} | {row[2] or ''} | {row[5]} | {row[8]} | {row[10]}")

    ws = wb["05-字段追溯检查点"]
    ids = [row[0] for row in ws.iter_rows(min_row=4, values_only=True) if row[0]]
    print(f"\n== 05-字段追溯检查点（{len(ids)} 个）==")
    print("、".join(ids))
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
