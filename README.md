# meeting-to-strategy

把 Get 笔记、讯飞、通义听悟等 ASR 工具导出的会议纪要，重构为可决策的《战略洞察分享报告》Word 文档。

核心方法是“九步重构模型”：

1. 信息盘点与降噪
2. 提炼主线
3. 执行摘要
4. 议题 MECE 化
5. 对照建模
6. 横向洞察萃取
7. 决策清单与路线图
8. 风险、张力与待决
9. 信息核验附录

## Skill 文件

Codex / Claude Code skill 入口：

```text
SKILL.md
```

详细方法论：

```text
references/methodology.md
```

## 生成 Word 报告

```bash
cd scripts
npm install
node build_report.js example_content.json output.docx
```

如果运行在已有 `docx` 全局包的环境，也可以：

```bash
export NODE_PATH=$(npm root -g)
node build_report.js example_content.json output.docx
```

## 输入格式

`scripts/build_report.js` 顶部注释包含完整 `content.json` schema。最小示例见：

```text
scripts/example_content.json
```

## 安全原则

- 不替决策者拍板。
- ASR 人名、数字、机构名必须进入待核清单。
- “会议原话”必须来自原始逐字稿，不可杜撰。
- 纪要里未定的事项，在报告中写成待决或待研究。

## License

MIT
