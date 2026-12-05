#!/usr/bin/env python3
"""S4-UAT-004 商机经理岗位 UAT 脚本生成器。

数据源：data/scenarios.yaml、data/fixtures.yaml、data/reasons.yaml、data/checkpoints.yaml
产物：out/S4-UAT-004-opportunity-manager-UAT.xlsx

脚本只做确定性渲染：同一份数据重复生成的单元格内容完全一致，便于 diff 与复核。
"""
from __future__ import annotations

import json
import sys
import re
import zipfile
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "out"
OUT_FILE = OUT_DIR / "S4-UAT-004-opportunity-manager-UAT.xlsx"

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8")
    except Exception:
        pass

FONT = "Microsoft YaHei"
TITLE_FONT = Font(name=FONT, size=15, bold=True, color="1F3864")
HEAD_FONT = Font(name=FONT, size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name=FONT, size=9)
SMALL_FONT = Font(name=FONT, size=8)
HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
SECTION_FILL = PatternFill("solid", fgColor="DDEBF7")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="B4C6E7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def load_yaml(name: str) -> dict:
    with (ROOT / "data" / name).open(encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def load_data() -> dict:
    return {
        "fixtures": load_yaml("fixtures.yaml"),
        "reasons": load_yaml("reasons.yaml"),
        "scenarios": load_yaml("scenarios.yaml"),
        "checkpoints": load_yaml("checkpoints.yaml"),
    }


def money(cent) -> str:
    if cent is None:
        return "—"
    return f"{cent / 100:,.2f}"


def title_row(ws, row: int, text: str, span: int):
    ws.cell(row=row, column=1, value=text).font = TITLE_FONT
    ws.cell(row=row, column=1).alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    ws.row_dimensions[row].height = 28


def header_row(ws, row: int, headers: list[str], widths: list[int] | None = None):
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=text)
        cell.font = HEAD_FONT
        cell.fill = HEAD_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[row].height = 30
    if widths:
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width


def body(ws, row: int, values: list, height: int | None = None, fills: list | None = None):
    for idx, value in enumerate(values, start=1):
        cell = ws.cell(row=row, column=idx, value=value)
        cell.font = BODY_FONT
        cell.alignment = WRAP_TOP
        cell.border = BORDER
        if fills and fills[idx - 1]:
            cell.fill = fills[idx - 1]
    if height:
        ws.row_dimensions[row].height = height


def section(ws, row: int, text: str, span: int):
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name=FONT, size=10, bold=True, color="1F3864")
    cell.fill = SECTION_FILL
    cell.alignment = Alignment(vertical="center")
    for col in range(1, span + 1):
        ws.cell(row=row, column=col).fill = SECTION_FILL
        ws.cell(row=row, column=col).border = BORDER
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    ws.row_dimensions[row].height = 22


def sheet_cover(wb, data):
    ws = wb.active
    ws.title = "00-封面与说明"
    ws.sheet_properties.tabColor = "1F4E79"
    for col, width in enumerate([18, 30, 22, 46], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    title_row(ws, 1, "会员空间平台 · 商机经理岗位 UAT 脚本（S4-UAT-004）", 4)
    ws.cell(row=2, column=1, value="版本 v1.0.0 ｜ 文档编号 S4-UAT-004 ｜ 数据集 S4-UAT-004-FIX-A ｜ 全部为虚构数据").font = SMALL_FONT
    ws.merge_cells("A2:D2")

    section(ws, 4, "一、文档信息", 4)
    info = [
        ("文档编号", "S4-UAT-004", "适用阶段", "Stage iv 联调、试运行与上线"),
        ("被测岗位", "商机经理", "关联模块", "用户验收与兼容性测试"),
        ("脚本版本", "v1.0.0", "数据集版本", "1.0.0（FIX-A）"),
        ("场景数 / 用例数", f"{len(data['scenarios']['scenarios'])} / {sum(len(s['steps']) for s in data['scenarios']['scenarios'])}", "检查点数", str(len(data["checkpoints"]["checkpoints"]))),
        ("依赖", "S4-E2E 端到端联调（可用接口桩先跑）", "交付物", "本 Excel + 执行说明 Markdown"),
        ("数据合规", "不含真实企业、真实人名、真实联系方式", "金额单位", "库内为分，展示为元"),
    ]
    row = 5
    for left_key, left_val, right_key, right_val in info:
        ws.cell(row=row, column=1, value=left_key).font = Font(name=FONT, size=9, bold=True)
        ws.cell(row=row, column=2, value=left_val).font = BODY_FONT
        ws.cell(row=row, column=3, value=right_key).font = Font(name=FONT, size=9, bold=True)
        ws.cell(row=row, column=4, value=right_val).font = BODY_FONT
        for col in range(1, 5):
            ws.cell(row=row, column=col).border = BORDER
            ws.cell(row=row, column=col).alignment = WRAP_TOP
        ws.row_dimensions[row].height = 20
        row += 1

    section(ws, row + 1, "二、执行信息（执行人现场填写，缺一不可）", 4)
    exec_row = row + 2
    exec_items = [
        ("执行人", "＿＿＿＿＿＿", "执行日期", "＿＿＿＿-＿＿-＿＿"),
        ("测试环境版本号", "＿＿＿＿＿＿", "执行轮次", "第 ＿ 轮"),
        ("浏览器 / 客户端", "＿＿＿＿＿＿", "数据集版本", "1.0.0（FIX-A）"),
    ]
    for left_key, left_val, right_key, right_val in exec_items:
        ws.cell(row=exec_row, column=1, value=left_key).font = Font(name=FONT, size=9, bold=True)
        ws.cell(row=exec_row, column=2, value=left_val).font = BODY_FONT
        ws.cell(row=exec_row, column=3, value=right_key).font = Font(name=FONT, size=9, bold=True)
        ws.cell(row=exec_row, column=4, value=right_val).font = BODY_FONT
        for col in range(1, 5):
            ws.cell(row=exec_row, column=col).border = BORDER
            ws.cell(row=exec_row, column=col).fill = WARN_FILL
            ws.cell(row=exec_row, column=col).alignment = WRAP_TOP
        ws.row_dimensions[exec_row].height = 20
        exec_row += 1

    section(ws, exec_row + 1, "三、结果统计（自动汇总，执行后刷新）", 4)
    stat_row = exec_row + 2
    last = 3 + sum(len(s["steps"]) for s in data["scenarios"]["scenarios"])
    stats = [
        ("计划用例数", f"=COUNTA('03-UAT脚本'!A5:A{last})"),
        ("Pass", f"=COUNTIF('03-UAT脚本'!L5:L{last},\"Pass\")"),
        ("Fail", f"=COUNTIF('03-UAT脚本'!L5:L{last},\"Fail\")"),
        ("Blocked", f"=COUNTIF('03-UAT脚本'!L5:L{last},\"Blocked\")"),
        ("通过率", f"=IFERROR(COUNTIF('03-UAT脚本'!L5:L{last},\"Pass\")/COUNTA('03-UAT脚本'!A5:A{last}),0)"),
        ("阻塞率", f"=IFERROR(COUNTIF('03-UAT脚本'!L5:L{last},\"Blocked\")/COUNTA('03-UAT脚本'!A5:A{last}),0)"),
    ]
    for idx, (label, formula) in enumerate(stats):
        r = stat_row + idx // 2
        col = 1 + (idx % 2) * 2
        ws.cell(row=r, column=col, value=label).font = Font(name=FONT, size=9, bold=True)
        cell = ws.cell(row=r, column=col + 1, value=formula)
        cell.font = BODY_FONT
        if label in ("通过率", "阻塞率"):
            cell.number_format = "0.0%"
        for c in (col, col + 1):
            ws.cell(row=r, column=c).border = BORDER
        ws.row_dimensions[r].height = 20

    tail = stat_row + 4
    section(ws, tail, "四、使用说明", 4)
    notes = [
        "1. 先按 01-执行说明 准备环境与账号，按 02-场景清单 的顺序执行（S01→S11），每条用例独立记录。",
        "2. 03-UAT脚本 每一行是一条可独立判定的用例；实测结果必须写具体现象或数值，不得只写「正常」。",
        "3. 涉及推荐理由的用例，必须核对 I 列「字段追溯」并在 05-字段追溯检查点 用对应命令复算一次。",
        "4. 结论只能取 Pass / Fail / Blocked / N/A；Fail 与 Blocked 必须在 12-缺陷与偏差记录 建单。",
        "5. 全部执行完成后，把 11-执行记录 填满，并在封面「执行信息」签字，脚本才算完成。",
    ]
    for idx, text in enumerate(notes):
        cell = ws.cell(row=tail + 1 + idx, column=1, value=text)
        cell.font = BODY_FONT
        cell.alignment = WRAP_TOP
        ws.merge_cells(start_row=tail + 1 + idx, start_column=1, end_row=tail + 1 + idx, end_column=4)
        ws.row_dimensions[tail + 1 + idx].height = 22

    ws.sheet_view.showGridLines = False


def sheet_guide(wb, data):
    ws = wb.create_sheet("01-执行说明")
    ws.sheet_properties.tabColor = "2E75B6"
    for col, width in enumerate([16, 100], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    title_row(ws, 1, "执行说明（读这一段就能独立跑完）", 2)
    rows = [
        ("环境要求", "浏览器 Chromium 系最近两个大版本；工作台地址由实施方提供；本脚本不依赖外网第三方服务。"),
        ("系统版本", "在被测系统「关于」页记录版本号与构建时间，填入每条用例的 O 列与 11-执行记录。"),
        ("账号矩阵", "商机经理-甲（本机构，主执行账号）、商机经理-乙（本机构，并发用）、商机经理-丁（其他机构）、招商业务员-丙（越权用）。密码由环境管理员现场发放，不写入任何文件。"),
        ("数据装载", "导入 data/fixtures.yaml 对应的演示数据（会员 4 条、需求 5 条、供给 6 条、推荐 3 条、机会 2 条），导入后核对记录数与数据集版本 1.0.0。"),
        ("执行顺序", "S01 → S11 顺序执行；S03 需要两个浏览器同时在线；S06 需要数据库或后台管理权限改字段并重跑匹配。"),
        ("判定规则", "Pass=实际结果与本行预期完全一致且证据已留存；Fail=结果不符；Blocked=依赖的环境/数据/上游功能不可用；N/A=本环境不适用（须写明原因）。"),
        ("证据留存", "接口类用例保存响应体截图或 JSON（含状态码）；页面类用例保存关键页面截图，文件名写成 用例编号-序号.png；同目录留一份文本化的断言输出。"),
        ("缺陷分级", "S1 阻断（无法继续执行）、S2 严重（核心流程错误）、S3 一般（局部错误有绕行）、S4 轻微（文案/样式）。"),
        ("记录规则", "同一用例重复执行时保留多条记录，不改历史；结论变化必须写进备注并关联缺陷号。"),
        ("中断续跑", "任何时候中断，先看 11-执行记录 里最后一条已完成的用例，从下一条继续，不重跑已 Pass 的用例（S03/S06 例外，需复位数据后重跑）。"),
        ("复跑清单", "1) 重新导入数据；2) 运行 python scripts/validate_uat.py 确认脚本自身完好；3) 运行 python -m unittest discover -s tests -v 确认判定桩用例全绿；4) 按顺序执行 03-UAT脚本。"),
        ("交付前自检", "场景数≥8、每场景用例≥2、每条用例有预期结果与字段追溯（适用时）、无真实主体名与真实联系方式。"),
    ]
    row = 3
    for key, value in rows:
        ws.cell(row=row, column=1, value=key).font = Font(name=FONT, size=9, bold=True)
        ws.cell(row=row, column=1).fill = SECTION_FILL
        ws.cell(row=row, column=2, value=value).font = BODY_FONT
        for col in (1, 2):
            ws.cell(row=row, column=col).border = BORDER
            ws.cell(row=row, column=col).alignment = WRAP_TOP
        ws.row_dimensions[row].height = 46
        row += 1
    ws.sheet_view.showGridLines = False


def sheet_scenarios(wb, data):
    ws = wb.create_sheet("02-场景清单")
    ws.sheet_properties.tabColor = "548235"
    headers = ["场景编号", "场景名称", "验证目标", "优先级", "关联AC", "用例数",
               "前置数据摘要", "主要数据对象", "检查点", "执行状态"]
    widths = [10, 26, 44, 9, 10, 8, 46, 30, 18, 12]
    title_row(ws, 1, "场景清单（共 %d 个场景）" % len(data["scenarios"]["scenarios"]), len(headers))
    header_row(ws, 3, headers, widths)
    row = 4
    for sc in data["scenarios"]["scenarios"]:
        cp_ids = sorted({cp for step in sc["steps"] for cp in (step.get("checks") or [])})
        body(ws, row, [
            sc["id"], sc["name"], sc["goal"], sc["priority"],
            "、".join("AC%s" % n for n in sc["ac"]), len(sc["steps"]),
            sc["precond"], "、".join(sc["fixtures"]), "、".join(cp_ids) or "—", "未执行",
        ], height=56)
        row += 1
    total = row - 1
    ws.auto_filter.ref = f"A3:J{total}"
    ws.freeze_panes = "A4"
    ws.cell(row=row, column=1, value="合计").font = Font(name=FONT, size=9, bold=True)
    ws.cell(row=row, column=6, value=f"=SUM(F4:F{total})").font = Font(name=FONT, size=9, bold=True)
    for col in range(1, 11):
        ws.cell(row=row, column=col).border = BORDER


def steps_rows(data):
    rows = []
    for sc in data["scenarios"]["scenarios"]:
        for step in sc["steps"]:
            rows.append((sc, step))
    return rows


def sheet_cases(wb, data):
    ws = wb.create_sheet("03-UAT脚本")
    ws.sheet_properties.tabColor = "C00000"
    headers = ["用例编号", "场景编号", "场景名称", "优先级", "执行角色", "前置数据",
               "操作步骤", "预期结果", "字段追溯（理由 ← 字段）", "检查点",
               "实测结果", "结论", "执行人", "执行日期", "测试环境版本号", "证据文件", "缺陷编号", "备注"]
    widths = [11, 9, 24, 7, 13, 40, 42, 52, 46, 12, 22, 9, 11, 11, 15, 18, 12, 16]
    rows = steps_rows(data)
    title_row(ws, 1, "UAT 脚本（%d 条用例；模糊处一律以预期结果为准）" % len(rows), len(headers))
    header_row(ws, 3, headers, widths)
    row = 4
    for sc, step in rows:
        precond = sc["precond"] if "precond" not in step else step["precond"] + "；场景前置：" + sc["precond"]
        body(ws, row, [
            step["id"], sc["id"], sc["name"], sc["priority"], "商机经理",
            f"{precond}；数据：{'、'.join(sc['fixtures'])}",
            step["action"], step["expect"], step.get("trace", "—"),
            "、".join(step.get("checks") or []) or "—",
            "", "", "", "", "", "", "", "",
        ], height=74)
        # 待填列用浅色底，便于现场识别
        for col in (11, 12, 13, 14, 15, 16, 17, 18):
            ws.cell(row=row, column=col).fill = WARN_FILL
        row += 1
    last = row - 1
    ws.auto_filter.ref = f"A3:R{last}"
    ws.freeze_panes = "C4"

    dv = DataValidation(type="list", formula1='"Pass,Fail,Blocked,N/A"', allow_blank=True,
                        showErrorMessage=True, errorTitle="结论取值非法",
                        error="只能填 Pass / Fail / Blocked / N/A")
    ws.add_data_validation(dv)
    dv.add(f"L4:L{last}")

    ws.print_title_rows = "3:3"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def sheet_matrix(wb, data):
    ws = wb.create_sheet("04-推荐理由追溯矩阵")
    ws.sheet_properties.tabColor = "BF8F00"
    headers = ["理由码", "理由名称", "权重", "理由模板（UI 文案）",
               "字段追溯（占位符 ← 表.字段）", "字段清单", "判定式（可执行）", "边界与缺失处理", "关联检查点"]
    widths = [9, 16, 7, 52, 46, 34, 44, 40, 12]
    title_row(ws, 1, "推荐理由字段追溯矩阵：每条理由都必须能落到具体字段", len(headers))
    header_row(ws, 3, headers, widths)
    cp_by_reason = {}
    for cp in data["checkpoints"]["checkpoints"]:
        if cp.get("reason_code"):
            cp_by_reason.setdefault(cp["reason_code"], []).append(cp["id"])
    row = 4
    for spec in data["reasons"]["reasons"]:
        mapping = "；".join(f"{{{name}}} ← {path}" for name, path in spec["field_map"].items())
        body(ws, row, [
            spec["code"], spec["name"], spec["weight"], spec["template"], mapping,
            "、".join(dict.fromkeys(spec["field_map"].values())),
            spec["rule"], spec["boundary"],
            "、".join(cp_by_reason.get(spec["code"], ["—"])),
        ], height=64)
        row += 1
    ws.auto_filter.ref = f"A3:I{row - 1}"
    ws.freeze_panes = "B4"


def sheet_checkpoints(wb, data):
    ws = wb.create_sheet("05-字段追溯检查点")
    ws.sheet_properties.tabColor = "7030A0"
    headers = ["检查点", "类型", "名称", "适用场景", "关联用例", "理由码",
               "追溯到字段", "期望值", "判据命令（可复算）", "失败长相"]
    widths = [9, 10, 26, 10, 18, 9, 46, 44, 46, 40]
    title_row(ws, 1, "字段追溯与业务规则检查点（%d 条，全部可用命令复算）" % len(data["checkpoints"]["checkpoints"]), len(headers))
    header_row(ws, 3, headers, widths)
    row = 4
    for cp in data["checkpoints"]["checkpoints"]:
        body(ws, row, [
            cp["id"], cp["kind"], cp["name"], cp["scenario"], "、".join(cp["cases"]),
            cp.get("reason_code") or "—", "、".join(cp["fields"]), cp["expect"],
            cp["method"], cp["fail_look"],
        ], height=58)
        row += 1
    ws.auto_filter.ref = f"A3:J{row - 1}"
    ws.freeze_panes = "A4"


def sheet_members(wb, data):
    ws = wb.create_sheet("06-数据-会员")
    ws.sheet_properties.tabColor = "375623"
    headers = ["会员编号", "机构名称（虚构）", "会员等级", "行业编码", "行业名称", "所在区域",
               "认证标签", "联系人（虚构）", "电话（保留段）", "邮箱（保留域）"]
    widths = [11, 26, 9, 12, 20, 13, 24, 16, 16, 30]
    title_row(ws, 1, "测试数据 · 会员（全部虚构）", len(headers))
    header_row(ws, 3, headers, widths)
    row = 4
    for m in data["fixtures"]["members"]:
        body(ws, row, [
            m["id"], m["name"], m["member_level"], m["industry_code"], m["industry_name"],
            m["region_code"], "、".join(m["verified_tags"]), m["contact"], m["phone"], m["email"],
        ], height=26)
        row += 1
    ws.freeze_panes = "A4"


def sheet_demands(wb, data):
    ws = wb.create_sheet("07-数据-需求")
    ws.sheet_properties.tabColor = "375623"
    headers = ["需求编号", "发布会员", "需求标题", "需求类型", "行业编码", "区域",
               "预算（元）", "预算（分）", "期望产能", "单位", "要求资质", "期望交付", "状态", "提交时间"]
    widths = [10, 11, 34, 12, 12, 13, 13, 13, 11, 8, 14, 13, 9, 17]
    title_row(ws, 1, "测试数据 · 需求（全部虚构）", len(headers))
    header_row(ws, 3, headers, widths)
    row = 4
    for d in data["fixtures"]["demands"]:
        body(ws, row, [
            d["id"], d["org_id"], d["title"], d["demand_type"], d["industry_code"], d["region_code"],
            money(d["budget_cent"]), d["budget_cent"] if d["budget_cent"] is not None else "—",
            d["expected_capacity"], d["capacity_unit"], d["required_tag"],
            d["expected_delivery_date"] or "—", d["publish_status"], d["submitted_at"],
        ], height=30)
        row += 1
    ws.freeze_panes = "A4"


def sheet_supplies(wb, data):
    ws = wb.create_sheet("08-数据-供给")
    ws.sheet_properties.tabColor = "375623"
    headers = ["供给编号", "所属会员", "供给类型", "行业编码", "服务区域", "月产能", "单位",
               "报价下限（分）", "报价上限（分）", "可提供日期", "历史成交单数", "履约评分"]
    widths = [10, 11, 12, 12, 30, 10, 8, 15, 15, 17, 14, 11]
    title_row(ws, 1, "测试数据 · 供给（全部虚构）", len(headers))
    header_row(ws, 3, headers, widths)
    row = 4
    for s in data["fixtures"]["supplies"]:
        body(ws, row, [
            s["id"], s["org_id"], s["supply_type"], s["industry_code"], "、".join(s["service_regions"]),
            s["capacity_per_month"], s["capacity_unit"], s["price_min_cent"], s["price_max_cent"],
            s["available_from"], s["history_deal_count"],
            s["history_score"] if s["history_score"] is not None else "—",
        ], height=26)
        row += 1
    ws.freeze_panes = "A4"


def sheet_recommendations(wb, data):
    ws = wb.create_sheet("09-数据-推荐与理由快照")
    ws.sheet_properties.tabColor = "375623"
    headers = ["推荐编号", "需求", "供给", "推荐分", "排序", "理由码", "理由文案（按字段渲染）",
               "字段路径", "字段实时值（渲染时现取）", "evidence 快照", "一致性"]
    widths = [10, 8, 9, 8, 6, 9, 52, 42, 46, 40, 10]
    title_row(ws, 1, "测试数据 · 推荐记录与理由快照（evidence 必须与字段实时值一致）", len(headers))
    header_row(ws, 3, headers, widths)
    import render_reason

    matrix = {r["code"]: r for r in data["reasons"]["reasons"]}
    demands = {d["id"]: d for d in data["fixtures"]["demands"]}
    supplies = {s["id"]: s for s in data["fixtures"]["supplies"]}
    row = 4
    for rec in data["fixtures"]["recommendations"]:
        first = True
        for reason in rec["reasons"]:
            spec = matrix[reason["code"]]
            demand = demands[rec["demand_id"]]
            supply = supplies[rec["supply_id"]]
            text = render_reason.render(reason["code"], data, demand, supply)
            live = "；".join(
                f"{name} ← {path}（{render_reason.fmt(render_reason.resolve(data['fixtures'], demand, supply, path))}）"
                for name, path in spec["field_map"].items())
            verdict = render_reason.check_reason(rec, reason, data)
            body(ws, row, [
                rec["id"] if first else "", rec["demand_id"] if first else "",
                rec["supply_id"] if first else "", rec["score"] if first else "",
                rec["rank"] if first else "", reason["code"], text,
                "；".join(reason["fields"]), live,
                "；".join(f"{k}={v}" for k, v in reason["evidence"].items()),
                "一致" if verdict["ok"] else "不一致：" + "、".join(verdict["problems"]),
            ], height=40)
            first = False
            row += 1
    ws.freeze_panes = "B4"


def sheet_compliance(wb, data):
    ws = wb.create_sheet("10-数据合规核验")
    ws.sheet_properties.tabColor = "BF8F00"
    headers = ["核验项", "规则", "覆盖字段", "判定命令", "期望结果", "实测结果"]
    widths = [18, 52, 34, 46, 30, 22]
    title_row(ws, 1, "数据虚构性核验（对应验收标准 3）", len(headers))
    header_row(ws, 3, headers, widths)
    rows = [
        ("机构名标记", "每个会员机构名必须包含「（样例）」，并含说明性字号", "members.name",
         "python scripts/validate_uat.py", "4/4 命中标记", ""),
        ("联系人命名", "联系人必须以「样例联系人-」开头，不得使用常见真实姓名", "members.contact",
         "python scripts/validate_uat.py", "4/4 合规", ""),
        ("电话保留段", "电话必须匹配 000-0000-NNNN，禁止真实号段", "members.phone",
         "python scripts/validate_uat.py", "4/4 合规", ""),
        ("邮箱保留域", "邮箱域名必须为 .invalid 或 example.com", "members.email",
         "python scripts/validate_uat.py", "4/4 合规", ""),
        ("真实主体名黑名单", "不得出现真实企业名、真实人名（内置黑名单）", "全部文本单元格",
         "python scripts/validate_uat.py", "0 命中", ""),
        ("证件与信用代码", "不得出现 18 位身份证号或统一社会信用代码", "全部文本单元格",
         "python scripts/validate_uat.py", "0 命中", ""),
        ("金额与日期", "金额为分的整数；日期为 ISO-8601", "demands.budget_cent、supplies.price_*",
         "python scripts/validate_uat.py", "全部为整数/ISO 日期", ""),
    ]
    row = 4
    for item in rows:
        body(ws, row, list(item), height=40)
        ws.cell(row=row, column=6).fill = WARN_FILL
        row += 1


def sheet_execution(wb, data):
    ws = wb.create_sheet("11-执行记录")
    ws.sheet_properties.tabColor = "7F7F7F"
    headers = ["场景编号", "场景名称", "执行人", "执行日期", "测试环境版本号",
               "通过用例数", "失败用例数", "阻塞用例数", "场景结论", "缺陷编号", "备注"]
    widths = [10, 26, 12, 13, 16, 11, 11, 11, 11, 14, 30]
    title_row(ws, 1, "执行记录（每个场景一行，执行人/日期/环境版本号必填）", len(headers))
    header_row(ws, 3, headers, widths)
    row = 4
    for sc in data["scenarios"]["scenarios"]:
        body(ws, row, [sc["id"], sc["name"], "", "", "", "", "", "", "", "", ""], height=24)
        for col in range(3, 12):
            ws.cell(row=row, column=col).fill = WARN_FILL
        row += 1
    ws.freeze_panes = "A4"


def sheet_defects(wb, data):
    ws = wb.create_sheet("12-缺陷与偏差记录")
    ws.sheet_properties.tabColor = "7F7F7F"
    headers = ["缺陷编号", "严重级别", "关联用例", "现象（实测）", "期望结果", "复现步骤", "状态", "提交人", "提交日期"]
    widths = [14, 9, 14, 40, 40, 46, 10, 11, 13]
    title_row(ws, 1, "缺陷与偏差记录（示例行仅示范写法，正式执行时替换）", len(headers))
    header_row(ws, 3, headers, widths)
    body(ws, 4, ["DEF-SAMPLE-001", "S3", "S05-06",
                 "R-002 卡片显示了产能理由，但 SUP-004 月产能 300 低于需求 800",
                 "产能不满足时不得生成 MR-04 理由", "复现：打开 D-001 匹配面板 → 查看 R-002 理由详情",
                 "示例（关闭）", "样例执行人", "2026-01-06"], height=44)
    row = 5
    for _ in range(12):
        body(ws, row, [""] * 9, height=24)
        row += 1
    ws.freeze_panes = "A4"


def sheet_sla(wb, data):
    ws = wb.create_sheet("13-超时与SLA规则")
    ws.sheet_properties.tabColor = "7F7F7F"
    headers = ["规则项", "阈值（小时/工作日）", "触发条件", "提醒对象", "升级规则", "关闭方式", "对应用例"]
    widths = [24, 18, 44, 16, 40, 34, 12]
    title_row(ws, 1, "超时提醒规则（S11 判定依据）", len(headers))
    header_row(ws, 3, headers, widths)
    sla = data["fixtures"]["sla"]
    rows = [
        ("首次联系超时", sla["first_contact_hours"], "采纳后超过阈值仍无 first_contact_at",
         "机会负责人", f"再超 {sla['escalate_after_hours']} 小时升级主管", "点击已处理并填写说明", "S11-01/02/03"),
        ("洽谈纪要超时", sla["minutes_hours"], "线下对接 meeting_at 后超过阈值仍无纪要",
         "机会负责人", "与首次联系超时分开计数", "补录纪要后自动关闭", "S11-06"),
        ("结项超时", f"{sla['closing_workdays']} 个工作日", "线下对接完成后超过阈值未结项",
         "机会负责人 + 主管", "超期 2 个工作日升级", "结项后自动关闭", "S10 全场景"),
        ("提醒抑制窗口", sla["suppress_window_hours"], "同一机会同一提醒类型在窗口内重复触发",
         "—", "窗口内只推送一次", "窗口结束才能再次推送", "S11-02"),
        ("升级阈值", sla["escalate_after_hours"], "提醒产生后超过阈值未处理",
         "主管角色", "每 24 小时最多一次", "处理或关闭提醒", "S11-03"),
    ]
    row = 4
    for item in rows:
        body(ws, row, list(item), height=40)
        row += 1


def _sheet_targets(zf: zipfile.ZipFile) -> dict:
    """把工作表名映射到 xl/worksheets/sheetN.xml。"""
    wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
    rels_xml = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    rid_target = {}
    for tag in re.findall(r"<Relationship\b[^>]*>", rels_xml):
        rid = re.search(r'Id="([^"]+)"', tag)
        target = re.search(r'Target="([^"]+)"', tag)
        if rid and target:
            path = target.group(1).lstrip("/")
            rid_target[rid.group(1)] = path if path.startswith("xl/") else "xl/" + path
    out = {}
    for tag in re.findall(r"<sheet\b[^>]*>", wb_xml):
        name = re.search(r'name="([^"]+)"', tag)
        rid = re.search(r'r:id="([^"]+)"', tag) or re.search(r'id="(rId\d+)"', tag)
        if name and rid and rid.group(1) in rid_target:
            out[name.group(1)] = rid_target[rid.group(1)]
    return out


def cache_formula_values(path: Path, data: dict) -> None:
    """给公式单元格补上缓存值，让不重算的读取方也能看到统计结果。

    openpyxl 只能写公式、写不了结果，这里按公式语义用 Python 算出同一批数字，
    直接补进 sheet XML 的 <v>；同时置 fullCalcOnLoad，Excel 打开时仍会重算。
    """
    total = len(steps_rows(data))
    values = {
        ("00-封面与说明", "B18"): total,   # 用例总数
        ("00-封面与说明", "D18"): 0,       # Pass 数（未执行时为 0）
        ("00-封面与说明", "B19"): 0,       # Fail 数
        ("00-封面与说明", "D19"): 0,       # Blocked 数
        ("00-封面与说明", "B20"): 0,       # 通过率
        ("00-封面与说明", "D20"): 0,       # 阻塞率
        ("02-场景清单", "F15"): total,     # 各场景用例数合计
    }

    with zipfile.ZipFile(path) as zf:
        targets = _sheet_targets(zf)
        entries = [(info, zf.read(info.filename)) for info in zf.infolist()]

    def inject(xml: str, coord: str, value) -> str:
        pattern = re.compile(r'(<c r="%s"[^>]*>)(.*?)(</c>)' % coord, re.S)

        def repl(match):
            head, inner, tail = match.groups()
            if "<f>" not in inner:
                return match.group(0)
            inner = re.sub(r"<v>.*?</v>", "", inner, flags=re.S)
            return f"{head}{inner}<v>{value}</v>{tail}"

        return pattern.sub(repl, xml, count=1)

    by_sheet = {}
    for (sheet, coord), value in values.items():
        by_sheet.setdefault(sheet, {})[coord] = value

    patched = {}
    for sheet, cells in by_sheet.items():
        xml = next(payload for info, payload in entries if info.filename == targets[sheet]).decode("utf-8")
        for coord, value in cells.items():
            xml = inject(xml, coord, value)
        patched[targets[sheet]] = xml.encode("utf-8")

    wb_xml = next(payload for info, payload in entries if info.filename == "xl/workbook.xml").decode("utf-8")
    if 'fullCalcOnLoad="1"' not in wb_xml:
        wb_xml = wb_xml.replace("<calcPr", '<calcPr fullCalcOnLoad="1"')
    patched["xl/workbook.xml"] = wb_xml.encode("utf-8")

    tmp = path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for info, payload in entries:
            out.writestr(info, patched.get(info.filename, payload))
    tmp.replace(path)


def main() -> int:
    data = load_data()
    wb = Workbook()
    sheet_cover(wb, data)
    sheet_guide(wb, data)
    sheet_scenarios(wb, data)
    sheet_cases(wb, data)
    sheet_matrix(wb, data)
    sheet_checkpoints(wb, data)
    sheet_members(wb, data)
    sheet_demands(wb, data)
    sheet_supplies(wb, data)
    sheet_recommendations(wb, data)
    sheet_compliance(wb, data)
    sheet_execution(wb, data)
    sheet_defects(wb, data)
    sheet_sla(wb, data)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_FILE)
    cache_formula_values(OUT_FILE, data)

    stats = {
        "file": OUT_FILE.name,
        "bytes": OUT_FILE.stat().st_size,
        "sheets": wb.sheetnames,
        "scenario_count": len(data["scenarios"]["scenarios"]),
        "case_count": len(steps_rows(data)),
        "checkpoint_count": len(data["checkpoints"]["checkpoints"]),
        "reason_count": len(data["reasons"]["reasons"]),
        "trace_cases": sum(1 for _, s in steps_rows(data) if s.get("trace")),
    }
    (OUT_DIR / "build-stats.json").write_text(
        json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
