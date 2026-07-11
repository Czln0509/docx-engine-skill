---
name: docx-engine
description: Generate professionally formatted Word documents (CUMCM 数学建模论文格式) with native OMML equations, three-line tables (三线表), correct Chinese/English font separation, auto-numbered figures/tables/equations via SEQ fields, and a Word-COM PDF verification loop. Trigger when the user asks to 生成 word 文档 / docx / 数学建模格式 / 论文格式 / 三线表 / word 公式, or wants to fix formatting of AI-generated Word documents.
---

# docx-engine: 高保真 Word 文档生成

核心原则:**你只写内容,不写格式代码**。所有格式由预先测试好的模板与脚本保证。禁止现场手写 python-docx 格式代码(字体/边框/公式),那是格式错误的根源。

## 工作流(严格按顺序)

1. **写 Markdown 源文件**(如 `paper.md`),遵循下方书写约定。
2. **渲染**: `python C:/Users/A/.claude/skills/docx-engine/scripts/build.py paper.md 输出.docx --pdf`
   - 管线: pandoc(LaTeX→OMML 真公式) → postprocess(三线表/公式编号/题注 SEQ 域) → Word COM(刷新域、导出 PDF)。
   - `--pdf` 需要本机 MS Word;若 Word 被占用报 COM 错误,可先不带 `--pdf` 生成 docx。
3. **视觉验证**: 用 Read 工具逐页阅读导出的 PDF,检查:公式是否为真公式且编号右对齐、三线表是否正确、图表编号顺序、跨页断裂、字体。发现问题回到第 1 步改 Markdown,重新渲染。**不要直接改 docx**。
4. 全部通过后交付 docx(PDF 是校验副产品,一并给用户)。

## Markdown 书写约定

### 公式(自动转为 Word 原生 OMML 公式)
- 行内公式: `$x_i$`;显示公式独立成段用 `$$...$$`,会自动居中并在右侧生成 `(n)` 自动编号。
- 全部用标准 LaTeX,禁止用 Unicode 字符(如 Σ、⁽¹⁾、α)拼公式。希腊字母写 `\alpha`,求和写 `\sum_{i=1}^{n}`,矩阵用 `\begin{bmatrix}`。
- 正文引用公式编号直接写"式(1)"(编号按显示公式出现顺序,可预测)。
- 不要给公式加显示编号文本,编号由脚本自动加。

### 表格(自动转为三线表)
- 用管道表,**必须带题注**,题注行写在表格下一行: `: 站点基本信息`(不要自己写"表1",编号自动加,题注自动置于表上方居中)。
- 表头自动加粗居中,单元格自动居中,自动生成 顶线1.5pt/栏目线0.75pt/底线1.5pt 无竖线。

### 图片(自动编号题注)
- 独立成段: `![图题文字](figure1.png)`(不要写"图1",自动编号,题注置于图下方居中)。
- 图片先用 matplotlib 等生成 PNG(dpi≥200,中文字体设置 `plt.rcParams['font.sans-serif']=['SimHei']; plt.rcParams['axes.unicode_minus']=False`),按出现顺序引用。
- 控制宽度: `![图题](fig.png){width=12cm}`。

### 章节与特殊段落
- `# 一、问题重述` = 一级标题(黑体四号居中),`## 1.1 问题背景` = 二级(黑体左对齐),`###` = 三级。
- 论文大标题、摘要用 custom-style div:

```markdown
::: {custom-style="Title"}
基于XXX的XXX模型
:::

::: {custom-style="Abstract Title"}
摘  要
:::

正文摘要段落直接写(普通段落即可)。

::: {custom-style="Keywords"}
**关键词:** 关键词一;关键词二;关键词三
:::
```

- 摘要页结束后分页: 单独一行 `\newpage`。
- 参考文献: 每条一段普通段落,`[1] 作者. 书名[M]...`。
- 代码附录: 用 fenced code block(自动 Consolas 10pt)。

### 字体规则(模板已内置,无需任何操作)
正文=宋体+Times New Roman 小四、1.5 倍行距、首行缩进 2 字符;标题=黑体;题注=宋体五号加粗居中。**永远不要在 Markdown 里尝试控制字体。**

## 常见错误

- 公式里有中文会导致 pandoc LaTeX 解析失败 → 中文放公式外,或用 `\text{}`。
- 管道表内不能有块级元素;单元格内公式可用 `$...$`。
- 图片路径用相对于 md 文件的路径或绝对路径。
- pandoc 报错时先检查 LaTeX 语法(用 `$$` 配对、花括号闭合)。
- 若需修改格式规范本身(如字号、页边距),改 `scripts/make_template.py` 并重新运行生成模板,不要在文档层面打补丁。

## 文件位置

- 模板: `assets/template_cumcm.docx`(由 `scripts/make_template.py` 生成)
- 脚本: `scripts/build.py`(入口)、`scripts/postprocess.py`、`scripts/verify.py`
