# 经营汇报总控 · Executive Report Control

一个跨平台 Agent Skill，用于起草、改写和检查经营汇报、周会／月会材料、年度报告、领导讲话、战略规划与汇报 PPT。

A portable Agent Skill for reviewing and rewriting executive business reports, annual reports, leadership speeches, strategy decks, and DOCX/PPTX presentations.

## 能做什么

- 按周会、月会、年度报告、领导讲话和战略规划选择不同结构。
- 把过程流水账改为“成果—做法—案例／数字—经营意义”。
- 把任务部署整理为“目标—里程碑与指标—措施”。
- 检查空话标题、过程词、抽象表达、无依据归因和缺失行动。
- 只读检查 DOCX／PPTX 的字号、图表口径、页数和最终稿占位符。
- 酒店经营材料可选 `hotel` 配置，额外检查 RGI／STR。

## 技能目录

```text
.agents/skills/executive-report-control/
├── SKILL.md
├── references/
│   ├── report-patterns.md
│   ├── writing-rules.md
│   └── presentation.md
└── scripts/
    └── check_report.py
```

技能只包含通用方法和虚构示例，不包含任何特定公司的内部制度、领导个人信息或真实经营数据。

## 安装

### Codex 与 GitHub Copilot

本仓库使用 `.agents/skills/` 目录。将仓库放入项目后，支持该目录的客户端可发现技能。GitHub Copilot 也支持 `.github/skills/`、`.claude/skills/` 等位置，具体以所用客户端版本为准。

### Claude Code

将 `.agents/skills/executive-report-control/` 整个目录复制到项目的 `.claude/skills/`，或复制到用户级 `~/.claude/skills/`。

### Cursor

将 `.agents/skills/executive-report-control/` 整个目录复制到项目的 `.cursor/skills/`。

### 其他支持 Agent Skills 的平台

保留技能目录及相对路径，将平台技能加载器指向该目录。核心要求是 `SKILL.md` 中包含 `name` 和 `description`，并可读取 `references/` 与 `scripts/`。

## 自检脚本依赖

```bash
python -m pip install -r requirements.txt
```

示例：

```bash
python .agents/skills/executive-report-control/scripts/check_report.py report.pptx --kind month
python .agents/skills/executive-report-control/scripts/check_report.py annual.docx --kind annual
python .agents/skills/executive-report-control/scripts/check_report.py hotel.pptx --kind month --profile hotel
```

脚本不会修改被检查的文件。FAIL 表示存在必须先修正的问题，WARN 表示需要结合语义和场景人工判断。

## 自然语言使用示例

- “帮我搭一份年度经营分析会报告提纲，重点成果必须有数字和案例托底。”
- “检查这份月会 PPT，看看有没有过程词、空话标题和无法验收的动作。”
- “把这段领导讲话改成总结、风险研判、任务部署和结尾回扣的结构。”
- “检查这份 DOCX 是否有占位符、无口径图表和不适合投影的小字。”

## 公开检索与分发

公开仓库可用于直接下载，也可通过支持 GitHub Agent Skills 的工具检索和安装。发布后建议使用 `gh skill publish --dry-run` 做发布前验证，再根据目标平台的审核规则提交专属市场。

## 许可证

本项目采用 MIT License，详见 `LICENSE`。

## 数据与安全

- 不将未经授权的内部材料、个人评价或经营敏感信息写入技能。
- 运行自检前自行审阅脚本；不要在不可信环境中自动执行未知技能脚本。
- 技能不会自动上传被检查的文件。
