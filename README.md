# 写总结 · write-summary

[![CI](../../actions/workflows/ci.yml/badge.svg)](../../actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

给 AI 助手用的 [Agent Skill](https://agentskills.io)。指给它一个装材料的文件夹，它写出年终总结、述职报告、项目复盘，或者按原格式填好 Word、Excel 考核表。每个数字都能指回某份文件的某一处。如果懒得整理，也可将大部分材料所在的总文件夹给它。

| 空白模板 | 填好的成品 |
|:-:|:-:|
| <img src="docs/images/blank.svg" alt="空白的年度考核登记表" width="400"> | <img src="docs/images/form.svg" alt="填好的年度考核登记表：入职时间标为待补充，签名和学院意见留空" width="400"> |

<sub>用仓库里的示例生成，由 Word 渲染。人物、单位和数据都是虚构的。材料里没有入职时间，所以标了“待补充”；签名要本人签，意见由学院填，所以留空。</sub>

## 为什么做这个

总结和考核表要签上自己的名字交出去。文笔平一点没关系，写错一个数字、把校级写成省级，后果由签字的人承担。这个技能针对的是 AI 代写时最容易出的几类错：

| 常见的错 | 这里怎么处理 |
|---|---|
| 编造或估算数字 | 每句事实都要标来源，脚本逐条核对，对不上就不出文件 |
| 把去年的业绩写进今年 | 历年总结只用来学文风和版式，引用其中的数据会被提醒 |
| 两份材料数字打架，AI 悄悄选一个 | 把两种说法和文件名摆出来，由你决定 |
| 填完表，版式乱了、公式没了 | 只写模板的副本，写完自动比对样式、列宽、公式、图片 |
| 缺的内容含糊带过 | 写成 `【待补充：缺什么】`，交付时逐条列出 |

## 安装

需要能读写本地文件、能运行命令的 AI 助手，以及 Python 3.10+。推荐装 [uv](https://docs.astral.sh/uv/)，脚本依赖会自动处理。

下面命令里的 `OWNER` 请换成本页网址中 `github.com/` 后面的账号名。

**通用方式**，适用于 Claude Code、Codex、Cursor 等，需要 Node.js：

```shell
npx skills add OWNER/write-summary
```

**Claude Code 插件**：

```shell
claude plugin marketplace add OWNER/write-summary
claude plugin install write-summary@write-summary
```

**手动安装**：从 [Releases](../../releases/latest) 下载 zip，解压得到 `write-summary` 文件夹，放进助手的技能目录（Claude Code 是 `~/.claude/skills/`）。

## 使用

把材料放进一个文件夹，直接说要什么：

> 材料都在 D:\考核\素材 里，去年的总结也在。帮我写 2026 年度工作总结，风格跟去年差不多。

> 把模板文件夹里的考核登记表填了，材料在上一级目录。

它会先盘点和读取材料，再**一次性**把提纲或字段对照、数据冲突、缺失信息发给你确认，之后才动笔。成品放在素材文件夹下的 `写总结_输出`，同名文件自动加 `_v2`，不会覆盖。

文件夹里放得越全越好写：考核通知、空白表格、往年总结、工作量表、论文清单、证书照片都可以。

### 核对长什么样

草稿里每句事实后面跟着来源，出 Word 时自动去掉：

```text
全年讲授两门课、三个教学班，共256学时。〔来源：2026教学工作量.xlsx 授课!2-4；计算：96+64+96=256〕
```

写错了就过不了关。下面是脚本的真实输出，材料里是 256 学时、校级优秀：

```text
## 没有出处或对不上，必须改（2）
- 第1段“全年授课300学时。”：数字 300 在所引素材中找不到
- 第1段“指导的论文获省级优秀。”：“省级”在所引素材中找不到，级别和奖项须照原文写

核对未通过。
```

完整示例见 [`examples/`](examples)：[总结草稿](examples/draft.md)、[考核表填写内容](examples/form-values.json)、[统计表填写内容](examples/sheet-values.json)。

<details>
<summary>看总结成品</summary>

<img src="docs/images/summary.svg" alt="2026年度工作总结的 Word 成品，沿用往年总结的版式" width="560">

</details>

## 支持的格式

| 用途 | 直接支持 | 需要本机有 Office、WPS 或 LibreOffice |
|---|---|---|
| 读材料 | docx、docm、xlsx、xlsm、pptx、pptm、pdf、txt、md、csv | doc、rtf、xls、ppt、wps、et、dps |
| 填表 | docx、docm、xlsx、xlsm | doc、wps、xls、et |
| 图片、扫描件 | 由 AI 看图转写后登记，再作为出处 | |
| 成品渲染成图片供目检 | | 全部格式 |

## 隐私

- 脚本全部在本机运行，没有联网代码。首次运行时 uv 会从 PyPI 下载依赖。
- **AI 读到的内容会发送给你所用的模型服务。** 材料能不能交给它，请先按单位规定判断。
- 文件名或正文带密级标志的文件默认不读，会先问你。这只是关键词识别，不能代替保密审查，涉密文件请不要放进来。
- 原始材料只读。交付前会用哈希值核对，确认一个字节都没变。

## 局限

- 脚本能核对数字、书名号里的名称、级别和奖项，核对不出因果、程度和归属。“推动了”“由我主持”是否属实，仍要你自己看。
- 看图转写可能认错字，涉及证书编号、金额时请对照原图。
- 表格嵌套很深、大量使用文本框的模板，字段可能识别不全，动手前请核对它列出的字段清单。

## 参与开发

```shell
git clone https://github.com/OWNER/write-summary.git
cd write-summary
uv run evals/make_fixtures.py demo   # 生成一套虚构材料，可以拿来试用
uv run pytest
uv run ruff check
```

欢迎提 issue 和 PR，尤其是没认对的表格样式。请先读 [贡献指南](CONTRIBUTING.md)，**不要上传真实的个人材料**。版本变化见 [更新日志](CHANGELOG.md)。

## English

An Agent Skill for Chinese-language year-end reports and appraisal forms. Point your AI assistant at a folder of Word, Excel, PowerPoint and PDF files, and it drafts the report or fills in the Word/Excel form in place. Every figure must cite a location in a source file, and scripts reject the output when a citation doesn't match. Originals are never modified. The instructions and script messages are in Chinese.

## 许可

[MIT](LICENSE)
