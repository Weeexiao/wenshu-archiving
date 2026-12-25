# 文书档案归档助手

面向日常管理类文书档案：各部门把资料放进约定的「待归档」目录，档案室跑一条命令，得到 `年度/永久|长期|短期/部门/四位序号-题名/文件` 的实体结构和永久/长期/短期三表目录。内置九建公司2025版范围（机器可读条目 `assets/rules/归档范围与期限.csv`），其他单位应替换对应制度与代码。本技能不处理建设项目六表三级目录。

## 一键模式（1.2.0 新增）

```text
python scripts/archive_run.py --inbox 待归档 --init                     :: 建部门投递骨架
python scripts/archive_run.py --inbox 待归档 --out 成果 --year 2026 --dry-run
python scripts/archive_run.py --inbox 待归档 --out 成果 --year 2026
```

一条命令完成：认部门（含简称别名）→ 按事项归单元 → 从制度表判期限 → 编档号（每期限每部门各自从 0001 起）→ 复制归位（sha256 校验、不删源、不覆盖）→ 生成三表目录 xlsx（版式对齐附件3）→ 出归档报告与 `待确认清单.csv` → 目录与实体自检。

- **期限不等于全自动**：仅凭文件名判期限实测约 66% 准确，脚本给「期限＋依据＋置信度」，档案室在 `待确认清单.csv` 填一列后 `--confirm` 回填重跑。
- **分次投递**：`--catalog 已有目录.xlsx` 接续最大号、合并旧记录；自动读取本年度已有目录；原期限复用并保留档号，明确修改期限时迁移原实体并续新档号，目录与人工确认合并保留。
- 完整约定（投递目录、`_说明.txt`、成果结构、给部门的一页话）见 [references/80-一键模式.md](references/80-一键模式.md)。

## 专家模式

资料零散、跨年度、需要人工判关联件时，仍可逐步做：读取部门范围 → 盘点去重 → 编制/续写三表 → `plan.csv` 驱动复制与对账，见 SKILL.md 第 1–4 节和 `references/98-成果结构与关联件.md`。

```text
python scripts/scan_source.py --src D:\待归档 --year 2026 --out 候选清单.md
python scripts/copy_units.py --plan plan.csv --root 成果\2026年 --dry-run
python scripts/check_archive.py --root 成果\2026年 --catalog 成果\2026年\九建公司2026年管理类档案目录.xlsx
```

支持 WorkBuddy、Codex 等可读取 SKILL.md、执行本地 Python 及编辑表格的 Agent。Python 3.11+，生成目录对账需 openpyxl，按 `scripts/requirements.txt` 准备。

## 验证

```text
python -m unittest discover -s tests -v
python scripts/eval_rules.py --catalog 往年目录.xlsx      :: 用往年成果回测期限建议命中率
python scripts/restore_resources.py                       :: 还原三表 Excel 模板
```

首次运行 `python scripts/restore_resources.py` 从内置文本资源还原三表模板，无需外部下载。所有业务资源随包携带。

## 版本

- 1.2.1：修复确认表同目录重跑时的目录遗漏、跨期限重复归档和确认值覆盖；自动合并已有目录，按内容校验复用，迁移原实体，失败回滚。
- 1.2.0：新增一键模式（`archive_run.py` + `classify.py` + `build_catalog.py` + 制度 CSV）、三表自动生成、待确认回填、续编与幂等重跑、目录实体自检、管线单元测试；SKILL.md 改为「一键模式主入口 + 专家模式」。
- 1.1.1：实体成果按「年度/期限/部门/四位序号-题名」输出，同事项关联件进同一单元，计划支持关联组；合并重复审批环节，修正重复 `--src` 合并、实体为零漏报等问题。

SkillHub 发布目录须有 SKILL.md 根文件；slug 为 `wenshu-archiving`，版本 1.2.1，MIT 许可。
