# -*- coding: utf-8 -*-
"""命令行校验：可直接跑，也可被 pytest 调用。退出码 0 通过 / 1 失败。"""
from __future__ import annotations

import json
import os
import sys

from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VERIFICATIONS = {"员工查验证书", "公开查询"}
GROUPS = {"AI 与数据", "云与基础设施", "前端与移动端", "硬件与嵌入式", "工业软件"}


def load(name: str):
    with open(os.path.join(ROOT, "data", name), encoding="utf-8") as f:
        return json.load(f)


def validate() -> list[str]:
    errs: list[str] = []
    q = load("qualifications.json")
    t = load("tech_stack.json")

    # AC1
    if len(q) < 12:
        errs.append("AC1 资质认证少于 12 项：%d" % len(q))
    for item in q:
        code = item["code"]
        if not code.startswith("QUAL-"):
            errs.append("AC1 资质编码命名空间错：%s" % code)
        if item["verification"] not in VERIFICATIONS:
            errs.append("AC1 %s 核验方式非法：%s" % (code, item["verification"]))
        if not item["name"] or not item["validity"]:
            errs.append("AC1 %s 名称或有效期为空" % code)

    # AC2
    if len(t) < 40:
        errs.append("AC2 技术栈少于 40 项：%d" % len(t))
    for item in t:
        code = item["code"]
        if not code.startswith("TECH-"):
            errs.append("AC2 技术栈编码命名空间错：%s" % code)
        if item["group"] not in GROUPS:
            errs.append("AC2 %s 分组非法：%s" % (code, item["group"]))
        if len(item["aliases"]) < 1 or not all(a.strip() for a in item["aliases"]):
            errs.append("AC2 %s 别名不足或为空" % code)

    # AC3
    qcodes = [x["code"] for x in q]
    tcodes = [x["code"] for x in t]
    if len(qcodes) != len(set(qcodes)):
        errs.append("AC3 资质编码组内有重复")
    if len(tcodes) != len(set(tcodes)):
        errs.append("AC3 技术栈编码组内有重复")
    both = set(qcodes) & set(tcodes)
    if both:
        errs.append("AC3 两组编码冲突：%s" % ", ".join(sorted(both)))

    # 双格式一致性
    wb = load_workbook(os.path.join(ROOT, "tag_dictionaries.xlsx"))
    if wb.sheetnames != ["资质认证", "技术栈"]:
        errs.append("xlsx 页签不符：%s" % wb.sheetnames)
    if wb["资质认证"].max_row - 1 != len(q):
        errs.append("xlsx 资质行数 %d ≠ JSON %d" % (wb["资质认证"].max_row - 1, len(q)))
    if wb["技术栈"].max_row - 1 != len(t):
        errs.append("xlsx 技术栈行数 %d ≠ JSON %d" % (wb["技术栈"].max_row - 1, len(t)))

    md_q = open(os.path.join(ROOT, "QUALIFICATIONS.md"), encoding="utf-8").read()
    md_t = open(os.path.join(ROOT, "TECH_STACK.md"), encoding="utf-8").read()
    for x in q:
        if x["code"] not in md_q:
            errs.append("Markdown 资质缺编码：%s" % x["code"])
    for x in t:
        if x["code"] not in md_t:
            errs.append("Markdown 技术栈缺编码：%s" % x["code"])
    return errs


if __name__ == "__main__":
    errors = validate()
    if errors:
        for e in errors:
            print("FAIL:", e)
        sys.exit(1)
    q = load("qualifications.json")
    t = load("tech_stack.json")
    print("PASS 资质 %d 项 / 技术栈 %d 项 / 两组编码冲突 0 / xlsx+Markdown 一致" % (len(q), len(t)))
