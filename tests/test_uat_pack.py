#!/usr/bin/env python3
"""UAT 交付包的自动化用例。

覆盖四件事：
  1) 脚本结构（场景数、用例完整性、字段追溯是否写明来源字段）；
  2) 推荐理由可复算（18 条理由、判定式、反向缺失）；
  3) 判定桩上的业务规则（采纳幂等、发送前复核、阶段跃迁、金额与满意度边界）；
  4) 数据合规与断言有效性（注入缺陷必须变红）。

运行：python -m unittest discover -s tests -v
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import render_reason  # noqa: E402
import uat_stub  # noqa: E402
import validate_uat as V  # noqa: E402


class ScriptStructureTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = V.load_data()
        cls.scenarios = cls.data["scenarios"]["scenarios"]
        cls.checkpoints = {cp["id"]: cp for cp in cls.data["checkpoints"]["checkpoints"]}

    def test_scenario_count_at_least_eight(self):
        self.assertGreaterEqual(len(self.scenarios), 8)

    def test_every_scenario_has_two_steps_and_full_text(self):
        for sc in self.scenarios:
            self.assertGreaterEqual(len(sc["steps"]), 2, sc["id"])
            self.assertTrue(sc["precond"].strip(), sc["id"])
            for step in sc["steps"]:
                self.assertTrue(step["action"].strip(), step["id"])
                self.assertTrue(step["expect"].strip(), step["id"])

    def test_field_trace_steps_declare_source_fields(self):
        traced = 0
        for sc in self.scenarios:
            for step in sc["steps"]:
                refs = step.get("checks") or []
                kinds = {self.checkpoints[r]["kind"] for r in refs if r in self.checkpoints}
                if "字段追溯" not in kinds:
                    continue
                traced += 1
                trace = step.get("trace") or ""
                self.assertIn("←", trace, step["id"])
                self.assertTrue(V.FIELD_PATH_RE.findall(trace), step["id"])
        self.assertGreaterEqual(traced, 8)

    def test_all_field_paths_resolve(self):
        for spec in self.data["reasons"]["reasons"]:
            for path in spec["field_map"].values():
                self.assertTrue(V.resolve_path_ok(self.data, path), path)
        for cp in self.data["checkpoints"]["checkpoints"]:
            for path in cp["fields"]:
                self.assertTrue(V.resolve_path_ok(self.data, path), path)

    def test_checkpoint_links_are_bidirectional(self):
        steps = {s["id"]: s for sc in self.scenarios for s in sc["steps"]}
        for cp in self.data["checkpoints"]["checkpoints"]:
            if cp["scenario"] == "ALL":
                continue
            for case_id in cp["cases"]:
                self.assertIn(case_id, steps, cp["id"])
                self.assertIn(cp["id"], steps[case_id].get("checks") or [], case_id)


class ReasonTraceTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = V.load_data()

    def test_all_reasons_pass(self):
        total = 0
        for rec in self.data["fixtures"]["recommendations"]:
            for item in render_reason.check_record(rec["id"], self.data):
                total += 1
                self.assertTrue(item["ok"], f"{rec['id']}/{item['code']}: {item['problems']}")
        self.assertEqual(total, 18)

    def test_reason_code_matches_registry(self):
        codes = {s["code"] for s in self.data["reasons"]["reasons"]}
        self.assertEqual(codes, set(render_reason.RULE_REGISTRY))

    def test_capacity_reason_absent_when_below_need(self):
        rec = next(r for r in self.data["fixtures"]["recommendations"] if r["id"] == "R-002")
        self.assertNotIn("MR-04", [x["code"] for x in rec["reasons"]])

    def test_industry_mismatch_kills_recommendation(self):
        sf = uat_stub.load_fixtures()
        supplies = {s["id"]: s for s in sf["supplies"]}
        demands = {d["id"]: d for d in sf["demands"]}
        self.assertFalse(render_reason.rule_mr_01(demands["D-001"], supplies["SUP-002"]))

    def test_rendered_text_contains_field_values(self):
        data = self.data
        demands = {d["id"]: d for d in data["fixtures"]["demands"]}
        supplies = {s["id"]: s for s in data["fixtures"]["supplies"]}
        for spec in data["reasons"]["reasons"]:
            text = render_reason.render(spec["code"], data, demands["D-001"], supplies["SUP-001"])
            self.assertNotIn("{", text)
            self.assertNotIn("}", text)


class BusinessRuleTest(unittest.TestCase):
    def setUp(self):
        self.svc = uat_stub.OpportunityService()
        # 规则单测只关心状态机本身，先清空夹具里的既有机会，避免 ALREADY_ADOPTED 干扰
        self.svc.opportunities = []
        self.now = "2026-01-06 10:00"

    def test_adopt_twice_is_rejected(self):
        opp = self.svc.adopt("D-001", "SUP-001", "样例商机经理-甲", self.now)
        with self.assertRaises(uat_stub.StubError) as ctx:
            self.svc.adopt("D-001", "SUP-001", "样例商机经理-甲", self.now)
        self.assertEqual(ctx.exception.code, "ALREADY_ADOPTED")
        self.assertEqual(ctx.exception.status, 409)
        self.assertEqual(len([o for o in self.svc.opportunities
                              if o.demand_id == "D-001" and o.supply_id == "SUP-001"]), 1)
        self.assertEqual(opp.stage, "已采纳")

    def test_send_requires_review(self):
        opp = self.svc.adopt("D-001", "SUP-001", "甲", self.now)
        message = self.svc.draft_message(opp)
        with self.assertRaises(uat_stub.StubError) as ctx:
            self.svc.send(opp, self.now)
        self.assertEqual(ctx.exception.code, "SEND_REQUIRES_REVIEW")
        self.assertIsNone(message.sent_at)
        self.svc.review(opp, "甲", "已确认话术")
        self.svc.send(opp, self.now)
        self.assertEqual(message.sent_at, self.now)

    def test_illegal_stage_transition(self):
        opp = self.svc.adopt("D-001", "SUP-001", "甲", self.now)
        with self.assertRaises(uat_stub.StubError) as ctx:
            self.svc.transition(opp, "线下已对接", self.now)
        self.assertEqual(ctx.exception.code, "ILLEGAL_STAGE_TRANSITION")
        self.assertEqual(ctx.exception.details["allowed_next"], ["对接中"])
        self.assertEqual(opp.stage, "已采纳")

    def test_meeting_time_must_be_future(self):
        opp = self.svc.adopt("D-001", "SUP-001", "甲", self.now)
        with self.assertRaises(uat_stub.StubError) as ctx:
            self.svc.transition(opp, "对接中", self.now, meeting_at="2026-01-01 14:00",
                                meeting_place="会员空间 3 层会议室 A", participants=["样例联系人-乙"])
        self.assertEqual(ctx.exception.code, "MEETING_IN_PAST")
        self.assertIn("meeting_at", ctx.exception.details["fields"])

    def test_satisfaction_bounds(self):
        opp = self.svc.adopt("D-001", "SUP-001", "甲", self.now)
        self.svc.transition(opp, "对接中", self.now, meeting_at="2026-02-10 14:00",
                            meeting_place="会员空间 3 层会议室 A", participants=["样例联系人-乙"])
        self.svc.transition(opp, "线下已对接", self.now)
        for bad in (0, 6):
            with self.assertRaises(uat_stub.StubError) as ctx:
                self.svc.close(opp, "未成交", None, bad, "客户预算冻结", self.now)
            self.assertEqual(ctx.exception.code, "SATISFACTION_OUT_OF_RANGE")
        self.svc.close(opp, "未成交", None, 5, "客户预算冻结", self.now)
        self.assertEqual(opp.satisfaction, 5)

    def test_amount_stored_in_cent(self):
        self.assertEqual(uat_stub.yuan_to_cent("12000.00"), 1200000)
        self.assertEqual(uat_stub.cent_to_yuan(1200000), "12000.00")
        with self.assertRaises(uat_stub.StubError):
            uat_stub.yuan_to_cent("12000.001")

    def test_closed_opportunity_is_readonly(self):
        opp = self.svc.adopt("D-001", "SUP-001", "甲", self.now)
        self.svc.transition(opp, "对接中", self.now, meeting_at="2026-02-10 14:00",
                            meeting_place="会员空间 3 层会议室 A", participants=["样例联系人-乙"])
        self.svc.transition(opp, "线下已对接", self.now)
        self.svc.close(opp, "成交", "12000.00", 5, "已签约", self.now)
        self.assertEqual(opp.deal_amount_cent, 1200000)
        with self.assertRaises(uat_stub.StubError) as ctx:
            self.svc.close(opp, "成交", "12000.00", 5, "重复结项", self.now)
        self.assertEqual(ctx.exception.code, "ALREADY_CLOSED")


class FictionTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = V.load_data()

    def test_member_identity_rules(self):
        marker = self.data["fixtures"]["fictional_marker"]
        prefix = self.data["fixtures"]["contact_prefix"]
        for m in self.data["fixtures"]["members"]:
            self.assertIn(marker, m["name"])
            self.assertTrue(m["contact"].startswith(prefix))
            self.assertRegex(m["phone"], r"^000-0000-\d{4}$")
            self.assertTrue(m["email"].endswith(".invalid"))

    def test_no_real_entity_names(self):
        text = "".join(str(self.data[k]) for k in ("fixtures", "reasons", "scenarios", "checkpoints"))
        for word in V.REAL_COMPANY + V.REAL_PERSON:
            self.assertNotIn(word, text)


class WorkbookTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.wb = V.load_workbook(V.XLSX)

    def test_sheets(self):
        self.assertEqual(self.wb.sheetnames, V.EXPECTED_SHEETS)

    def test_case_sheet_columns(self):
        headers = [c.value for c in self.wb["03-UAT脚本"][3]]
        for col in ("字段追溯（理由 ← 字段）", "检查点", "实测结果", "结论",
                    "执行人", "执行日期", "测试环境版本号"):
            self.assertIn(col, headers)

    def test_data_validation_on_conclusion(self):
        ws = self.wb["03-UAT脚本"]
        self.assertEqual(len(ws.data_validations.dataValidation), 1)
        dv = ws.data_validations.dataValidation[0]
        self.assertIn("Pass", dv.formula1)
        self.assertIn("Blocked", dv.formula1)


class AssertionEffectivenessTest(unittest.TestCase):
    """断言本身要有牙齿：注入缺陷后必须变红。"""

    def _run(self, mutation):
        data = V.load_data()
        wb = V.load_workbook(V.XLSX)
        wv = V.load_workbook(V.XLSX, data_only=True)
        V.apply_mutation(mutation, data, wb)
        return [r["code"] for r in V.Checker(data, wb, wv).run() if not r["ok"]]

    def test_industry_swap_turns_red(self):
        self.assertIn("reason_trace", self._run("industry_swap"))

    def test_missing_trace_turns_red(self):
        self.assertIn("trace_present", self._run("missing_trace"))

    def test_real_name_turns_red(self):
        self.assertIn("real_entity_blacklist", self._run("real_name"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
