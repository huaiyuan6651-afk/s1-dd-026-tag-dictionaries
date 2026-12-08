# -*- coding: utf-8 -*-
"""生成两组字典的 Markdown 与 xlsx，且两格式共用同一份数据源。"""
from __future__ import annotations

import csv
import json
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 每项：code / name / verification（员工查验证书 | 公开查询）/ validity
QUALIFICATIONS = [
    ("QUAL-HNTE", "高新技术企业", "公开查询", "认定有效期 3 年，到期需重新认定"),
    ("QUAL-SRDI", "专精特新中小企业", "公开查询", "认定有效期 3 年"),
    ("QUAL-ISO9001", "ISO 9001 质量管理体系认证", "员工查验证书", "证书有效期 3 年，每年监督审核"),
    ("QUAL-ISO27001", "ISO 27001 信息安全管理体系认证", "员工查验证书", "证书有效期 3 年，每年监督审核"),
    ("QUAL-ISO14001", "ISO 14001 环境管理体系认证", "员工查验证书", "证书有效期 3 年，每年监督审核"),
    ("QUAL-MLPS", "网络安全等级保护备案", "公开查询", "备案证明长期有效，等级变更需重新备案"),
    ("QUAL-MEDDEV", "医疗器械生产/经营许可", "公开查询", "许可证有效期 5 年"),
    ("QUAL-SWCOPY", "软件著作权登记", "公开查询", "登记证书长期有效"),
    ("QUAL-PATENT", "专利（发明/实用新型/外观）", "公开查询", "发明 20 年、实用新型与外观 10 年，自申请日起算"),
    ("QUAL-TM", "商标注册证", "公开查询", "有效期 10 年，可续展"),
    ("QUAL-CMMI", "CMMI 能力成熟度模型认证", "员工查验证书", "评估有效期 3 年"),
    ("QUAL-ISO20000", "ISO 20000 IT 服务管理体系认证", "员工查验证书", "证书有效期 3 年"),
    ("QUAL-ISO27701", "ISO 27701 隐私信息管理体系认证", "员工查验证书", "证书有效期 3 年"),
    ("QUAL-SOC2", "SOC 2 Type II 报告", "员工查验证书", "报告覆盖期通常 12 个月，需逐年更新"),
    ("QUAL-ICP", "增值电信业务经营许可证", "公开查询", "许可证有效期 5 年"),
]

# 每项：code / name / group / aliases（≥1）
TECH = [
    ("TECH-AI-PYTHON", "Python", "AI 与数据", ["py", "Python3"]),
    ("TECH-AI-PYTORCH", "PyTorch", "AI 与数据", ["torch"]),
    ("TECH-AI-TENSORFLOW", "TensorFlow", "AI 与数据", ["TF"]),
    ("TECH-AI-ONNX", "ONNX", "AI 与数据", ["Open Neural Network Exchange"]),
    ("TECH-DATA-PG", "PostgreSQL", "AI 与数据", ["PG", "Postgres"]),
    ("TECH-DATA-PGVECTOR", "pgvector", "AI 与数据", ["PG 向量扩展"]),
    ("TECH-DATA-REDIS", "Redis", "AI 与数据", ["缓存库"]),
    ("TECH-DATA-KAFKA", "Kafka", "AI 与数据", ["Apache Kafka"]),
    ("TECH-DATA-SPARK", "Spark", "AI 与数据", ["Apache Spark"]),
    ("TECH-DATA-PANDAS", "Pandas", "AI 与数据", ["pandas"]),
    ("TECH-CLOUD-DOCKER", "Docker", "云与基础设施", ["容器引擎"]),
    ("TECH-CLOUD-K8S", "Kubernetes", "云与基础设施", ["K8s"]),
    ("TECH-CLOUD-NGINX", "Nginx", "云与基础设施", ["反向代理"]),
    ("TECH-CLOUD-TERRAFORM", "Terraform", "云与基础设施", ["IaC"]),
    ("TECH-CLOUD-PROMETHEUS", "Prometheus", "云与基础设施", ["监控采集"]),
    ("TECH-CLOUD-GRAFANA", "Grafana", "云与基础设施", ["可视化面板"]),
    ("TECH-CLOUD-GITLABCI", "GitLab CI", "云与基础设施", ["CI/CD 流水线"]),
    ("TECH-CLOUD-AWS", "Amazon Web Services", "云与基础设施", ["AWS"]),
    ("TECH-CLOUD-ALIYUN", "阿里云", "云与基础设施", ["Aliyun"]),
    ("TECH-FE-REACT", "React", "前端与移动端", ["ReactJS"]),
    ("TECH-FE-TS", "TypeScript", "前端与移动端", ["TS"]),
    ("TECH-FE-VUE", "Vue", "前端与移动端", ["VueJS"]),
    ("TECH-FE-TDESIGN", "TDesign", "前端与移动端", ["腾讯设计体系"]),
    ("TECH-FE-VITE", "Vite", "前端与移动端", ["前端构建工具"]),
    ("TECH-FE-PLAYWRIGHT", "Playwright", "前端与移动端", ["端到端测试框架"]),
    ("TECH-FE-MINIAPP", "微信小程序原生框架", "前端与移动端", ["小程序原生"]),
    ("TECH-FE-FLUTTER", "Flutter", "前端与移动端", ["Dart UI 框架"]),
    ("TECH-FE-ELECTRON", "Electron", "前端与移动端", ["桌面端壳"]),
    ("TECH-HW-ARMCORTEX", "ARM Cortex", "硬件与嵌入式", ["ARM 内核"]),
    ("TECH-HW-STM32", "STM32", "硬件与嵌入式", ["意法半导体 MCU"]),
    ("TECH-HW-ESP32", "ESP32", "硬件与嵌入式", ["乐鑫 Wi-Fi MCU"]),
    ("TECH-HW-RTOS", "RTOS", "硬件与嵌入式", ["实时操作系统"]),
    ("TECH-HW-MODBUS", "Modbus", "硬件与嵌入式", ["工业现场总线"]),
    ("TECH-HW-MQTT", "MQTT", "硬件与嵌入式", ["轻量消息协议"]),
    ("TECH-HW-CAN", "CAN 总线", "硬件与嵌入式", ["Controller Area Network"]),
    ("TECH-IND-AUTOCAD", "AutoCAD", "工业软件", ["CAD"]),
    ("TECH-IND-SOLIDWORKS", "SolidWorks", "工业软件", ["三维建模"]),
    ("TECH-IND-PLM", "PLM", "工业软件", ["产品生命周期管理"]),
    ("TECH-IND-MES", "MES", "工业软件", ["制造执行系统"]),
    ("TECH-IND-SCADA", "SCADA", "工业软件", ["数据采集与监控"]),
    ("TECH-IND-SIMULINK", "Simulink", "工业软件", ["仿真建模"]),
    ("TECH-IND-MATLAB", "MATLAB", "工业软件", ["科学计算"]),
]

VERIFICATIONS = ("员工查验证书", "公开查询")
GROUPS = ("AI 与数据", "云与基础设施", "前端与移动端", "硬件与嵌入式", "工业软件")


def write_json() -> None:
    q = [{"code": c, "name": n, "verification": v, "validity": r}
         for c, n, v, r in QUALIFICATIONS]
    t = [{"code": c, "name": n, "group": g, "aliases": list(a)}
         for c, n, g, a in TECH]
    os.makedirs(os.path.join(ROOT, "data"), exist_ok=True)
    with open(os.path.join(ROOT, "data", "qualifications.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(q, f, ensure_ascii=False, indent=2)
        f.write("\n")
    with open(os.path.join(ROOT, "data", "tech_stack.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(t, f, ensure_ascii=False, indent=2)
        f.write("\n")


def write_markdown() -> None:
    lines = ["# 资质认证字典", "", "共 %d 项，编码命名空间 `QUAL-*`。" % len(QUALIFICATIONS), "",
             "| 编码 | 名称 | 核验方式 | 有效期规则 |", "|---|---|---|---|"]
    for c, n, v, r in QUALIFICATIONS:
        lines.append("| %s | %s | %s | %s |" % (c, n, v, r))
    lines += ["", "## 核验口径", "", "- 员工查验证书：查原件并留存扫描件，登记证书编号与到期日；",
              "- 公开查询：在官方公示平台按名称/编号检索，留存查询截图与日期。", ""]
    open(os.path.join(ROOT, "QUALIFICATIONS.md"), "w", encoding="utf-8", newline="\n").write("\n".join(lines))

    lines = ["# 技术栈标签字典", "", "共 %d 项，编码命名空间 `TECH-*`，每项至少 1 个搜索别名。" % len(TECH), ""]
    for g in GROUPS:
        items = [x for x in TECH if x[2] == g]
        lines += ["## %s（%d 项）" % (g, len(items)), "",
                  "| 编码 | 名称 | 别名（搜索用） |", "|---|---|---|"]
        for c, n, gg, a in items:
            lines.append("| %s | %s | %s |" % (c, n, " / ".join(a)))
        lines.append("")
    open(os.path.join(ROOT, "TECH_STACK.md"), "w", encoding="utf-8", newline="\n").write("\n".join(lines))


def _sheet(wb, title, headers, rows, widths):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append(row)
    for col, width in zip("ABCD", widths):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    return ws


def write_xlsx() -> None:
    wb = Workbook()
    wb.remove(wb.active)
    _sheet(wb, "资质认证", ["编码", "名称", "核验方式", "有效期规则"], QUALIFICATIONS, [18, 32, 16, 46])
    _sheet(wb, "技术栈", ["编码", "名称", "分组", "别名（/ 分隔）"],
           [(c, n, g, " / ".join(a)) for c, n, g, a in TECH], [22, 28, 18, 30])
    wb.save(os.path.join(ROOT, "tag_dictionaries.xlsx"))


if __name__ == "__main__":
    write_json()
    write_markdown()
    write_xlsx()
    print("qualifications=%d, tech=%d, groups=%d" %
          (len(QUALIFICATIONS), len(TECH), len(GROUPS)))
