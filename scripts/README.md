# build_report.js 使用说明

把结构化的 `content.json` 渲染成排版好的《战略洞察报告》Word 文档。

## 依赖
- Node.js
- npm 包 `docx`

推荐在 skill 根目录安装本地依赖：

```bash
npm install
```

若环境只有全局 `docx` 包，也可使用：

```bash
export NODE_PATH=$(npm root -g)
```

## 运行
```bash
node scripts/build_report.js scripts/example_content.json outputs/example-report.docx
```

## content.json 结构
完整字段说明见 `build_report.js` 顶部的注释块。所有字段可选——提供了就渲染，缺省的章节自动省略。最小可用示例见 `example_content.json`。

## 章节编号
章节序号（一、二、三…）由脚本按"实际提供了哪些章节"自动顺排，无需手填。

## 校验（可选）
若环境有 docx skill：
```bash
python /mnt/skills/public/docx/scripts/office/validate.py output.docx
```
