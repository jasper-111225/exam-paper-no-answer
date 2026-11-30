# exam-paper-no-answer

把附带标准答案的试卷（**PDF**、**Word `.doc` / `.docx`**）去除答案，生成学生用无答案版，并排版为可打印的 **A3 横版**：PDF 两联并排拼版，Word 直接设为 A3 横版。

## 功能特性

- **填空答案清除**：自动识别填空短下划线，删除线上答案字符并保留下划线。
- **解答过程清除**：删除以「解：」「【解】」「答案：」「【答案】」「【解答】」「【参考答案】」「解析」「【解析】」开头的整段解答，含公式、推导、结论与分值标注。
- **解答附图清除**：按矩形擦除解答中重画的相量图、定性曲线、等效电路；题干原图、电路图与伏安特性曲线保留。
- **标题去答案**：删除标题中的「答案」字样并重排标题。
- **A3 横版排版**：
  - PDF：两页并排拼到 A3 横版（1190.55 × 841.90 pt），保持原始比例，不拉伸变形。
  - Word：页面设为 A3 横版（420 × 297 mm）。
- **保留题干条件**：试卷给定的数值（电源电压、负载阻抗等）不属于答案，一律保留。

## 环境要求

| 依赖 | 用途 | 安装 |
|---|---|---|
| Python 3 | 运行去答案与拼版脚本 | — |
| PyMuPDF (`fitz`) | PDF 处理 | `pip install pymupdf` |
| python-docx | Word 处理 | `pip install python-docx` |
| Microsoft Word（Windows） | 旧版 `.doc` 转换、`.docx` 导出 PDF | 需本机安装 Word |

> 纯扫描图片 PDF 无法按字符擦除，需先 OCR 或回退到 Word 原件。

## 目录结构

```
exam-paper-no-answer/
├── SKILL.md                    # Skill 触发条件、流程与脚本索引
├── agents/doubao.yaml          # Skill 中文显示名
├── references/workflow.md      # 答案识别规则、边界注意、命名规范、校验清单
└── scripts/
    ├── pdf_strip.py            # PDF 去答案
    ├── impose_a3.py           # 无答案 PDF 两联拼版 A3 横版
    ├── docx_strip.py          # Word 去答案并设 A3 横版
    ├── doc_to_docx.ps1         # 旧版 .doc 经 Word COM 转 .docx
    └── docx_to_pdf.ps1         # .docx 经 Word COM 导出 PDF
```

## 使用流程

### 1. PDF 试卷

1. 先查看下划线与文字坐标，据此编写配置：

   ```bash
   python scripts/pdf_strip.py --dump 试卷.pdf
   ```

2. 编写去答案配置 JSON（示例见 `scripts/pdf_strip.py` 头注释），执行去答案：

   ```bash
   python scripts/pdf_strip.py strip_config.json
   ```

3. 拼版为 A3 横版：

   ```bash
   python scripts/impose_a3.py 无答案.pdf 无答案-A3横版.pdf
   ```

### 2. Word 试卷

- **`.docx`**：编写配置后直接运行：

  ```bash
  python scripts/docx_strip.py strip_config.json
  ```

- **旧版 `.doc`**：先经 Word COM 转换，再按 `.docx` 流程处理：

  ```powershell
  powershell -File scripts/doc_to_docx.ps1 -Input 试卷.doc -Output 试卷.docx
  python scripts/docx_strip.py strip_config.json
  # 需要 PDF 时再导出：
  powershell -File scripts/docx_to_pdf.ps1 -Input 无答案.docx -Output 无答案.pdf
  ```

### 配置要点

- `redact_rects`：每项格式为 `[页索引(从 0), x0, y0, x1, y1]`。
- `redact_images: true` 时矩形内附图随解答一并删除；题干图所在矩形不要列入。
- `solution_prefixes`：解答段前缀列表，可按试卷实际表述增删。
- `title_remove_words`：标题中需要删除的字样，默认 `["答案"]`。
- `a3: true`：将所有节改为 A3 横版；不需要改纸张时设为 `false`。

## 输出命名约定

- 无答案 PDF：`<原名去掉“答案”>(无答案).pdf`
- A3 拼版 PDF：`<原名>(无答案)-A3横版.pdf`
- Word 无答案版：`<原名>(无答案).docx`

## 校验清单

- [ ] 标题中无「答案」字样
- [ ] 填空线上答案全部清空，下划线仍在
- [ ] 选择题选项保留，所选项已清除
- [ ] 解答段、公式、结论、分值标注已删除
- [ ] 解答附图已删，题干原图完好
- [ ] 表格、密封线、得分栏、页码完好
- [ ] A3 横版比例不变、内容无裁切
- [ ] 文字层可检索，且检索不到原答案数字 / 结论

详细的答案识别规则与边界注意事项见 [`references/workflow.md`](references/workflow.md)。
