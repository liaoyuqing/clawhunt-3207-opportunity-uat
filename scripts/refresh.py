#!/usr/bin/env python3
"""一键刷新：生成工作簿 -> （可选）固化公式缓存 -> 自检。

LibreOffice 只在需要把公式结果固化进文件时用得上；找不到 soffice 时跳过这一步，
Excel / LibreOffice 打开工作簿时会自行计算公式。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "out" / "S4-UAT-004-opportunity-manager-UAT.xlsx"

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8")
    except Exception:
        pass


def run(cmd: list[str], **kwargs) -> int:
    print("$ " + " ".join(cmd))
    return subprocess.run(cmd, cwd=ROOT, **kwargs).returncode


def recalc() -> bool:
    soffice = os.environ.get("SOFFICE_BIN", "soffice")
    if shutil.which(soffice) is None and not Path(soffice).exists():
        print(f"[skip] 未找到 {soffice}，跳过公式缓存固化（打开表格时会自动计算）")
        return False
    with tempfile.TemporaryDirectory() as tmp:
        code = run([soffice, "--headless", "--norestore", "--convert-to", "xlsx",
                    "--outdir", tmp, str(XLSX)])
        produced = Path(tmp) / XLSX.name
        if code != 0 or not produced.exists():
            print("[skip] LibreOffice 转换失败，保留未固化的版本")
            return False
        shutil.copyfile(produced, XLSX)
        print(f"[ok] 已固化公式缓存：{XLSX.name}")
        return True


def main() -> int:
    env = dict(os.environ, PYTHONPATH=str(ROOT / "scripts"), PYTHONIOENCODING="utf-8")
    if run([sys.executable, "scripts/build_uat.py"], env=env) != 0:
        return 1
    cached = recalc()
    args = [sys.executable, "scripts/validate_uat.py", "--json", "out/validate-report.json"]
    if not cached:
        args.append("--skip-cache-check")
    return run(args, env=env)


if __name__ == "__main__":
    sys.exit(main())
