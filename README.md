# docx-engine

一个 Claude Code Skill，用于**高保真生成数学建模（CUMCM）格式的 Word 文档**，解决 AI 生成 Word 的通病：假公式、三线表做不了、中英文字体错乱、图表编号混乱、参考文献角标缺失。

## 核心思想

**内容与格式分离**：你（或 AI）只写 Markdown（正文 + LaTeX 公式），所有格式由预先测试好的确定性管线保证——而不是每次现场手写 python-docx 格式代码。

```
Markdown (含 LaTeX 公式)
  → Pandoc  （--reference-doc 套用样式母版，LaTeX 自动转 Word 原生 OMML 公式）
  → postprocess.py （三线表 / 公式编号 / 图表题注 SEQ 域 / 文献角标 / 表格不跨页）
  → Word COM （刷新域、导出 PDF 供视觉验证）
```

## 已实现的格式特性

| 特性 | 说明 |
|---|---|
| Word 原生可编辑公式 | LaTeX → OMML，双击可编辑；求和号上下限正确堆叠 |
| 公式自动编号 | 右对齐 `(n)`，正文可交叉引用 |
| 三线表 | 顶线/底线 1.5pt、栏目线 0.75pt、无竖线 |
| 列宽自适应 | 按内容计算并写死 tblGrid，表头不换行 |
| 表格不跨页 | cantSplit + keepNext，整表连题注整体移动 |
| 中英文字体分离 | 正文宋体 + Times New Roman，标题黑体 |
| 图/表/式自动编号 | SEQ 域，Word 刷新后连续编号 |
| 参考文献角标 | 正文 `[1]` 自动转上标 |

## 环境依赖

- **Pandoc**（Markdown → docx，公式转 OMML）
- **python-docx**、**lxml**（后处理 OOXML）
- **Microsoft Word** + **pywin32**（可选，用于 `--pdf` 刷新域并导出 PDF 做视觉验证）

## 用法

```bash
# 1) 写好 paper.md（见 SKILL.md 的书写约定）
# 2) 生成（--pdf 需本机装 Word）
python scripts/build.py paper.md output.docx --pdf
```

样式母版由 `scripts/make_template.py` 从 `assets/pandoc_default.docx` 生成为 `assets/template_cumcm.docx`。若要改字号/页边距/字体，改 `make_template.py` 后重新运行，不要在文档层面打补丁。

## 目录结构

```
docx-engine/
├── SKILL.md                    # Claude 工作流指令 + Markdown 书写约定
├── assets/
│   ├── pandoc_default.docx     # pandoc 默认 reference（母版基底）
│   └── template_cumcm.docx     # CUMCM 样式母版（生成物）
└── scripts/
    ├── build.py                # 入口：Pandoc + 后处理 + 验证
    ├── make_template.py        # 生成样式母版
    ├── postprocess.py          # 三线表 / 公式编号 / 题注 / 角标 / 不跨页
    └── verify.py               # Word COM 刷域 + 导出 PDF
```

## 设计经验

- **Word COM 会"规范化"文档**：给无样式的表补默认样式、把样式继承值具现化。凡是靠"删直接属性"的修法都可能被还原，更稳的是从**样式层**根治（如公式表用专门的无边框 `EqTable` 样式，避免被套上带边框的默认表样式）。
- **修 OOXML 格式 bug 先解包看真实 XML**，别靠猜（`zipfile` 读 `word/document.xml`）。子元素顺序敏感（如 `tblBorders` 必须在 `tblLayout` 之前）。
- **验证闭环**：导出 PDF 后逐页视觉检查，发现问题回到 Markdown/样式层修，格式代码不重写。
