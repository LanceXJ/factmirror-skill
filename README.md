# 镜鉴·FactMirror Skill

赛题一「自审机制与事实一致性校验」Skill 包，包名 `survey-self-audit`。

将多源材料解析为可定位证据，组织冲突预登记、受控分章生成、双线独立审计、修正复验与可回查交付。负责人：童昊／西安交通大学。

## 下载

- **推荐：** [下载 factmirror-skill.zip](https://github.com/LanceXJ/factmirror-skill/releases/download/v1.0.0/factmirror-skill.zip)
- [查看 v1.0.0 Release](https://github.com/LanceXJ/factmirror-skill/releases/tag/v1.0.0)
- 也可以通过 GitHub 的 **Code → Download ZIP** 下载源码。

## 开始使用

1. 下载并解压 `factmirror-skill.zip`。
2. 找到 `skill-package/SKILL.md`，从这里阅读流程、输入要求与质量门。
3. 将 `skill-package/` 作为 Skill 目录提供给你的 Agent，按 `SKILL.md` 的说明使用。

## 文件结构

```text
skill-package/
├── SKILL.md
├── references/       4 个生成、审计、陷阱与排查规则文件
└── scripts/          7 个解析、校验、报告安全与 Word 导出脚本（含无标注阅读版导出）
```

共 12 个 Skill 源文件。终稿验收通过后，除带【来源，位置】标注的 Word 终稿外，`make_reading_copy.py` 还会自动产出 `综述终稿-无标注阅读版.md / .docx`（仅移除来源标注、正文不变，仅供阅读，不替代审计终稿）。ZIP 不包含 App 配置、API Key、环境文件、历史任务状态或运行档案。

## 项目入口

公开网站：[factmirror.top](https://factmirror.top/)

真实体验需要在任务说明中提供报告主题、章节结构、逐章来源要求和最低字数；任务说明不作为正文事实来源。

## 校验边界

数值原文存在性校验只回答相应数值能否在材料中找到，不等于独立公式重算，也不保证外部事实真实性。来源标注与语义审计仍需结合披露范围和人工复核理解，不能据此宣称所有事实绝对正确。
