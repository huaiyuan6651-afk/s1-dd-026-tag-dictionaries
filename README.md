# 资质认证与技术栈标签字典

交付 pid 2405（S1-DD-026）。两组字典均提供 **xlsx 与 Markdown 两种格式**，由同一份常量表（`scripts/generate.py`）生成三种格式，避免漂移。

## 交付物

| 文件 | 内容 |
|---|---|
| `QUALIFICATIONS.md` / `tag_dictionaries.xlsx`（页签「资质认证」） | **15 项**资质认证：编码、名称、核验方式、有效期规则 |
| `TECH_STACK.md` / `tag_dictionaries.xlsx`（页签「技术栈」） | **42 项**技术栈：编码、名称、五组分组、搜索别名 |
| `data/qualifications.json` / `data/tech_stack.json` | 机读结构化数据，与另两种格式同源生成 |
| `scripts/generate.py` | 生成 Markdown + xlsx |
| `scripts/validate.py` | 命令行校验（三条验收 + 双格式一致性） |
| `tests/test_dictionaries.py` | 8 条 pytest 断言，逐条对应验收标准 |

## 运行

```bash
pip install -r requirements.txt
python -m pytest          # 8 passed
python scripts/validate.py  # PASS 资质 15 项 / 技术栈 42 项 / 两组编码冲突 0 / xlsx+Markdown 一致
python scripts/generate.py  # 从内嵌常量表重新生成三种格式（内容不变）
```

## 三条验收标准

| 验收 | 要求 | 本交付 | 断言 |
|---|---|---|---|
| 1 | 资质认证不少于 12 项，每项写明核验方式 | **15 项**，每项 `verification ∈ {员工查验证书, 公开查询}` + `validity` | `test_ac1_*` |
| 2 | 技术栈不少于 40 项，每项至少 1 个别名 | **42 项**，每项 ≥1 别名，覆盖五个分组 | `test_ac2_*` |
| 3 | 两组字典编码互不冲突 | 资质用 `QUAL-*`、技术栈用 `TECH-*`，交集为 0；组内无重复 | `test_ac3_*` |

## 核验方式口径

- **员工查验证书**：查证书原件并留存扫描件，登记证书编号与到期日；
- **公开查询**：在官方公示平台按名称/编号检索，留存查询截图与查询日期。

## 编码规则（自定，任务书未给定）

两组字典使用**不相交的命名空间**：

```
资质认证：QUAL-<简码>         例 QUAL-ISO27001
技术栈：  TECH-<分组>-<简码>  例 TECH-AI-PYTORCH
```

编码一经登记不复用；新增项追加，不改动既有 code。此规则为本单定义，写入本 README 供后续工单沿用。

## 分组

AI 与数据（10）、云与基础设施（9）、前端与移动端（9）、硬件与嵌入式（7）、工业软件（7），合计 **42**。

## 范围与合规

- 只含虚构测试数据，不出现客户名称；
- 不依赖任何外部服务或账号资质；无向境外发送数据的 SDK；
- 未包含：证书有效性实时查询接口、搜索服务实现、字典管理后台——本单只交付字典内容与双格式文件。
