<div align="center">

<img src="assets/banner.svg" alt="ob-reference-check — 论文投稿前的参考文献全面体检" width="800">

**[English](README.en.md)** · 中文

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg?style=for-the-badge)](LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-blue.svg?style=for-the-badge)](ob-reference-check/scripts/requirements.txt)
[![Formats](https://img.shields.io/badge/%E6%94%AF%E6%8C%81-.docx%20%2F%20.pdf%20%2F%20.md-orange.svg?style=for-the-badge)](#-%E5%BF%AB%E9%80%9F%E5%BC%80%E5%A7%8B)

</div>

# ob-reference-check 2.0.0

用于投稿前核查和多轮返修，适合采用作者—年份制的中英文论文。脚本筛查书目和正文引用，审读者逐处核实原文。最终报告区分确认需改、证据不足和未完成的检查。

[新版变化](CHANGELOG.md) · [审读流程与字段说明](ob-reference-check/SKILL.md) · [内置测试论文](tests/fixtures/test_paper.md)

<a id="checks"></a>

## 九类检查

| 检查项 | 复核重点 |
| --- | --- |
| 文献存在性 | 检索候选文献，未命中时再查出版商记录 |
| 书目信息 | 核对作者顺序、标题、年份、期刊、卷期、页码、文章编号和 DOI。数据库只提供起始页时，标记终止页待核 |
| 正文与文末对应 | 排查漏列、未引、合作者错配、同年 a/b 后缀和歧义 |
| 重复条目 | 核实题名或 DOI 重复的文献 |
| 时间线与预印本 | 区分在线优先、预排卷期、预印本和正式版本 |
| 列表内部一致性 | 核对同卷同期期页重叠、DOI 互换、排序和标题残留编号 |
| 引用恰当性 | 对照原文核实构念、量表、方法、方向、因果措辞和分析层级 |
| 格式 | 检查内部一致性。采用 APA 时可加 `--apa` 筛查格式线索 |
| 出版状态 | 追踪撤稿、更正和关注声明，阅读通知，判断是否影响被引用的结论 |

[旧版报告示意图](assets/report-demo.png)展示了基本布局。2.0 可展开“逐处引用依据与原文位置”，查看每个引用位置的证据。

## 🚀 快速开始

**方式一：告诉 AI 助手安装（最简单）**

复制粘贴到你的 AI 助手（Claude Code、Codex、Gemini CLI 等都适用）：

```
请帮我安装这个 Skill：https://github.com/gtskevin/ob-reference-check
安装后告诉我它能做什么。
```

**方式二：GitHub CLI**

```bash
# Claude Code
gh skill install gtskevin/ob-reference-check ob-reference-check --agent claude-code --scope user

# Codex
gh skill install gtskevin/ob-reference-check ob-reference-check --agent codex --scope user
```

**方式三：手动安装**

```bash
git clone https://github.com/gtskevin/ob-reference-check.git
# Claude Code
cp -r ob-reference-check/ob-reference-check ~/.claude/skills/
# Codex
cp -r ob-reference-check/ob-reference-check ~/.codex/skills/
```

<a id="manual-run"></a>

## 本地运行

使用 Python 3.9 或以上版本，在克隆的仓库根目录运行。下面先离线检查样稿，再演示如何比较返修稿、旧版初筛和回复信。第二个示例需替换为自己的文件路径。

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r ob-reference-check/scripts/requirements.txt
.venv/bin/python ob-reference-check/scripts/refcheck.py tests/fixtures/test_paper.md --offline --outdir review/demo
.venv/bin/python ob-reference-check/scripts/refcheck.py revised.docx --previous previous.json --response-letter reply.docx --apa --outdir review/round2
```

每轮使用新的输出目录。生成的 JSON 和 HTML 是初筛底稿。审读时优先检查新增或变化的论述。同一文献在不同段落承担的作用可能不同，旧稿的支撑判断不会自动沿用。仅出现在回复信里的文献可能是专门回应审稿人的，需结合上下文判断。

## 覆盖范围和隐私

- 支持 DOCX、文字版 PDF、Markdown 和纯文本。Word 会提取常规段落、表格、脚注和尾注。中文姓名边界、PDF 断词、文本框、修订内容和继承格式仍需人工确认。扫描件须先做 OCR。
- 在线检索可能向 Crossref、OpenAlex 和已配置的 Semantic Scholar 发送题名、DOI 或单条书目文本。数据库覆盖和限流会影响结果。仅允许使用本地缓存时加 `--offline`。报告含稿件片段，按论文材料保管。
- 未命中时保留待核状态。未查到出版更新记录也不能排除更正或撤稿。量表、方法和直接引语尤其需要核对原文。

## 从 1.x 升级

保留本地改动后更新整个技能目录。在新目录重新初筛，用 `--prepare-final` 建立新结论模板。证据字段与稿件绑定见[审读流程](ob-reference-check/SKILL.md)。如需立即检查上游版本，运行 `python3 ob-reference-check/scripts/check_update.py --force`。

[MIT 许可证](LICENSE)
