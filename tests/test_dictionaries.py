# -*- coding: utf-8 -*-
"""三条验收标准逐项断言。运行：python -m pytest -q"""
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

from validate import GROUPS, ROOT, VERIFICATIONS, load, validate


def test_ac1_at_least_12_qualifications():
    q = load("qualifications.json")
    assert len(q) >= 12, "资质认证应不少于 12 项，实际 %d" % len(q)


def test_ac1_every_qualification_has_verification_method():
    q = load("qualifications.json")
    for item in q:
        assert item["verification"] in VERIFICATIONS, "%s 核验方式非法：%s" % (
            item["code"], item["verification"])
        assert item["validity"], "%s 缺有效期规则" % item["code"]


def test_ac2_at_least_40_tech_items():
    t = load("tech_stack.json")
    assert len(t) >= 40, "技术栈应不少于 40 项，实际 %d" % len(t)


def test_ac2_every_item_has_alias():
    t = load("tech_stack.json")
    for item in t:
        assert len(item["aliases"]) >= 1, "%s 缺别名" % item["code"]
        assert all(a.strip() for a in item["aliases"]), "%s 别名含空串" % item["code"]


def test_ac2_five_groups_present():
    t = load("tech_stack.json")
    assert {x["group"] for x in t} == GROUPS, "五个分组未全覆盖"


def test_ac3_no_code_conflict():
    qcodes = {x["code"] for x in load("qualifications.json")}
    tcodes = {x["code"] for x in load("tech_stack.json")}
    assert not (qcodes & tcodes), "两组编码冲突：%s" % sorted(qcodes & tcodes)


def test_ac3_no_duplicate_within_group():
    for name in ("qualifications.json", "tech_stack.json"):
        codes = [x["code"] for x in load(name)]
        assert len(codes) == len(set(codes)), "%s 组内编码重复" % name


def test_dual_format_xlsx_and_markdown_consistent():
    assert validate() == [], "校验失败：%s" % validate()
