# 贡献指南

## 先说隐私

issue、PR 和测试里**不要出现真实材料**。考核表、总结、证书里常有身份证号、手机号和同事姓名，上传后很难彻底删除。要复现问题，请用虚构内容重做一份最小的文件；只是某种表格认不出来时，留下空表的结构就够了。

## 目录

| 位置 | 内容 |
|---|---|
| `skills/write-summary/SKILL.md` | AI 读的主说明：底线、流程、何时停下来问 |
| `skills/write-summary/references/` | 写作和填表的细则，用到时才读 |
| `skills/write-summary/scripts/` | 盘点、提取、核对、写入。`common.py` 是公共模块 |
| `evals/` | 虚构材料生成器，以及给 AI 跑的评测用例 |
| `examples/` | 示例草稿和填写内容，同时是测试数据 |
| `tests/` | 自动化测试，像 AI 那样从命令行调用脚本 |
| `tools/package.py` | 打包发布用的 zip |

## 改动之前

```shell
uv run pytest
uv run ruff check
```

几条约定：

- **三条底线不能松**：没有出处的不写，说法不一的不替用户选，原件不动。放宽核对规则的改动，请说明会漏掉哪类错误。
- 脚本修了缺陷，就补一个会因该缺陷失败的测试。
- 每个脚本单独可运行，依赖写在文件头部的 `# /// script` 里。报错用一句人能看懂的话，不抛堆栈。
- 脚本里不加联网代码。
- 改了 `SKILL.md` 或 `references/`，请用 `evals/evals.json` 里的用例实际跑一次，在 PR 里写明所用的助手、模型和结果。

`evals.json` 里的用例要由 AI 执行、由人判断，不在 CI 里跑。

## 发布

1. 版本号写在三处，改成一致：`SKILL.md`、`.claude-plugin/plugin.json`、`pyproject.toml`。运行 `uv lock` 更新锁文件。
2. 在 `CHANGELOG.md` 顶部加上这一版的内容。
3. 合并到 `main`。测试通过后，CI 发现版本号还没有对应的 Release，就会自动打标签、打包、发布。
