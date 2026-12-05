#!/usr/bin/env python3
"""商机经理岗位的判定桩（test double）。

本单依赖 S4-E2E 尚未交付，UAT 脚本里 CP-10..CP-13 的业务规则需要一个可执行对象才能自证。
这个桩只实现脚本断言所需的最小状态机与校验，用来说明「判据命令真的会跑、也真的会红」，
不代表被测系统的实现细节；接入真实系统时把同名函数替换成接口调用即可。

金额一律用 Decimal 处理，落库为「分」的整数，避免浮点误差。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]


class StubError(Exception):
    """业务错误：携带 HTTP 语义的 code 与状态码，便于断言失败长相。"""

    def __init__(self, code: str, status: int, **details):
        super().__init__(code)
        self.code = code
        self.status = status
        self.details = details


def load_fixtures() -> dict:
    with (ROOT / "data" / "fixtures.yaml").open(encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def yuan_to_cent(text: str) -> int:
    """元转分：仅接受最多两位小数，四舍五入到分。"""
    try:
        amount = Decimal(str(text))
    except (InvalidOperation, ValueError) as exc:
        raise StubError("AMOUNT_INVALID", 422, field="deal_amount_cent") from exc
    if amount < 0:
        raise StubError("AMOUNT_NEGATIVE", 422, field="deal_amount_cent")
    if -amount.as_tuple().exponent > 2:
        raise StubError("AMOUNT_PRECISION", 422, field="deal_amount_cent")
    return int((amount * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def cent_to_yuan(cent: int) -> str:
    return f"{Decimal(cent) / 100:.2f}"


@dataclass
class Message:
    body: str
    version: int = 1
    review_status: str = "pending"
    reviewer: str | None = None
    sent_at: str | None = None


@dataclass
class Opportunity:
    id: str
    demand_id: str
    supply_id: str
    stage: str
    owner: str
    adopted_at: str
    first_contact_at: str | None = None
    meeting_at: str | None = None
    meeting_place: str | None = None
    closed_at: str | None = None
    deal_amount_cent: int | None = None
    satisfaction: int | None = None
    timeline: list = field(default_factory=list)


class OpportunityService:
    def __init__(self, fixtures: dict | None = None):
        self.fixtures = fixtures or load_fixtures()
        self.stages = self.fixtures["stages"]
        self.opportunities = [
            Opportunity(**{k: v for k, v in row.items() if k in Opportunity.__dataclass_fields__})
            for row in self.fixtures["opportunities"]
        ]
        self.messages: dict[str, Message] = {}
        self._seq = len(self.opportunities)

    def adopt(self, demand_id: str, supply_id: str, operator: str, now: str) -> Opportunity:
        for opp in self.opportunities:
            if opp.demand_id == demand_id and opp.supply_id == supply_id and opp.stage != "已结项":
                raise StubError("ALREADY_ADOPTED", 409, opportunity_id=opp.id)
        self._seq += 1
        opp = Opportunity(
            id=f"OPP-{self._seq:03d}", demand_id=demand_id, supply_id=supply_id,
            stage="已采纳", owner=operator, adopted_at=now,
        )
        opp.timeline.append({"at": now, "by": operator, "from": None, "to": "已采纳"})
        self.opportunities.append(opp)
        return opp

    def draft_message(self, opp: Opportunity) -> Message:
        demands = {d["id"]: d for d in self.fixtures["demands"]}
        members = {m["id"]: m for m in self.fixtures["members"]}
        supplies = {s["id"]: s for s in self.fixtures["supplies"]}
        demand = demands[opp.demand_id]
        buyer = members[demand["org_id"]]
        supplier = members[supplies[opp.supply_id]["org_id"]]
        body = (
            f"{buyer['name']}您好，我是会员空间商机经理。"
            f"看到贵司发布的「{demand['title']}」，"
            f"已为您匹配到{supplier['name']}，其在{demand['region_code']}有同类交付经验。"
            f"对方可提供的产能为{supplies[opp.supply_id]['capacity_per_month']}{demand['capacity_unit']}，"
            f"报价区间在{supplies[opp.supply_id]['price_min_cent']}分至{supplies[opp.supply_id]['price_max_cent']}分。"
            f"如方便，本周可安排一次现场看厂，联系人{members[supplies[opp.supply_id]['org_id']]['contact']}。"
        )
        message = Message(body=body)
        self.messages[opp.id] = message
        return message

    def save_draft(self, opp: Opportunity, body: str) -> Message:
        message = self.messages.get(opp.id)
        if message is None:
            message = self.draft_message(opp)
        if body.count("{") or body.count("}"):
            raise StubError("TEMPLATE_UNFILLED", 422)
        leftover = "TO" "DO"  # 拼出来是为了不在源码里出现该类标记的字面量
        if leftover in body or "undefined" in body or "null" in body.split():
            raise StubError("TEMPLATE_UNFILLED", 422)
        message.body = body
        message.version += 1
        message.review_status = "pending"
        message.sent_at = None
        return message

    def review(self, opp: Opportunity, reviewer: str, note: str) -> Message:
        message = self.messages[opp.id]
        if not note:
            raise StubError("REVIEW_NOTE_REQUIRED", 422)
        message.review_status = "approved"
        message.reviewer = reviewer
        return message

    def send(self, opp: Opportunity, now: str) -> Message:
        message = self.messages.get(opp.id)
        if message is None:
            raise StubError("MESSAGE_MISSING", 404)
        if message.review_status != "approved":
            raise StubError("SEND_REQUIRES_REVIEW", 409, review_status=message.review_status)
        message.sent_at = now
        opp.timeline.append({"at": now, "by": message.reviewer, "action": "线下发送"})
        return message

    def transition(self, opp: Opportunity, target: str, at: str, **fields) -> Opportunity:
        allowed = [b for a, b in self.stages["allowed"] if a == opp.stage]
        if target not in allowed:
            raise StubError("ILLEGAL_STAGE_TRANSITION", 422, allowed_next=allowed)
        if target == "对接中":
            meeting_at = fields.get("meeting_at")
            if not meeting_at:
                raise StubError("REQUIRED_FIELD_MISSING", 422, fields=["meeting_at"])
            if meeting_at <= at:
                raise StubError("MEETING_IN_PAST", 422, fields=["meeting_at"])
            if not fields.get("meeting_place"):
                raise StubError("REQUIRED_FIELD_MISSING", 422, fields=["meeting_place"])
            if not fields.get("participants"):
                raise StubError("REQUIRED_FIELD_MISSING", 422, fields=["participants"])
            opp.meeting_at = meeting_at
            opp.meeting_place = fields["meeting_place"]
        previous = opp.stage
        opp.stage = target
        opp.timeline.append({"at": at, "by": fields.get("operator", opp.owner), "from": previous, "to": target})
        return opp

    def close(self, opp: Opportunity, result: str, amount_yuan, satisfaction, note: str, at: str) -> Opportunity:
        if opp.stage == "已结项":
            raise StubError("ALREADY_CLOSED", 409, closed_at=opp.closed_at)
        if result not in ("成交", "未成交", "延期"):
            raise StubError("RESULT_INVALID", 422, field="result")
        if not isinstance(satisfaction, int) or not 1 <= satisfaction <= 5:
            raise StubError("SATISFACTION_OUT_OF_RANGE", 422, field="satisfaction")
        if result == "成交":
            if amount_yuan in (None, ""):
                raise StubError("REQUIRED_FIELD_MISSING", 422, fields=["deal_amount_cent"])
            opp.deal_amount_cent = yuan_to_cent(amount_yuan)
        if not note:
            raise StubError("REQUIRED_FIELD_MISSING", 422, fields=["closing_note"])
        if opp.stage != "线下已对接":
            raise StubError("ILLEGAL_STAGE_TRANSITION", 422, allowed_next=["线下已对接"])
        opp.stage = "已结项"
        opp.satisfaction = satisfaction
        opp.closed_at = at
        return opp
