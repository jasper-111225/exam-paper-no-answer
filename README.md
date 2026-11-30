<div align="center">

# 📝 exam-paper-no-answer

**试卷去答案 · A3 横版排版工具**

把带标准答案的试卷（PDF / Word）一键生成学生用无答案版，并排版为可直接打印的 A3 横版。

![Python](https://img.shields.io/badge/Python-3-blue?logo=python&logoColor=white)
![PyMuPDF](https://img.shields.io/badge/PyMuPDF-2.1-red)
![python-docx](https://img.shields.io/badge/python--docx-1.2-1f425f)
![Platform](https://img.shields.io/badge/Platform-Windows-0078D6?logo=windows&logoColor=white)

</div>

---

## ✨ 功能亮点

| 模块 | 说明 |
| :--- | :--- |
| 🧹 **填空答案清除** | 自动识别填空短下划线，删除线上答案字符，下划线原样保留。 |
| 📄 **解答过程清除** | 整段删除「解：」「【解】」「答案：」「【答案】」等开头的解答，含公式、推导、结论与分值标注。 |
| 🖼️ **解答附图清除** | 按矩形擦除解答中重画的相量图、定性曲线、等效电路；题干原图与电路图完整保留。 |
| 🏷️ **标题去答案** | 自动删除标题中的「答案」字样并重排标题。 |
| 📐 **A3 横版排版** | PDF 两页并排拼版；Word 直接设为 A3 横版（420 × 297 mm），比例不变、不拉伸。 |
| 🛡️ **题干条件保留** | 试卷给定的电源电压、负载阻抗等数值不属于答案，一律保留。 |

## 📦 环境依赖

| 依赖 | 用途 | 安装方式 |
| :--- | :--- | :--- |
| Python 3 | 运行去答案与拼版脚本 | 官网安装 |
| PyMuPDF (`fitz`) | PDF 读取、擦除与拼版 | `pip install pymupdf` |
| python-docx | Word 段落与格式处理 | `pip install python-docx` |
| Microsoft Word（Windows） | 旧版 `.doc` 转换、`.docx` 导出 PDF | 本机安装 Word |

> ⚠️ 纯扫描图片 PDF 无法按字符擦除，需先 OCR 或回退到 Word 原件。

## 🗂 目录结构

```text
exam-paper-no-answer/
├── SKILL.md                    # 触发条件、工作流程与脚本索引
├── agents/
│   └── doubao.yaml             # Skill 中文显示名
├── references/
│   └── workflow.md             # 识别规则、边界注意、命名规范、校验清单
└── scripts/
    ├── pdf_strip.py            # PDF 去答案
    ├── impose_a3.py           # 无答案 PDF 两联拼版 A3 横版
    ├── docx_strip.py           # Word 去答案并设 A3 横版
    ├── doc_to_docx.ps1         # 旧版 .doc → .docx（Word COM）
    └── docx_to_pdf.ps1         # .docx → PDF（Word COM）
```

## 🚀 快速开始

### 1️⃣ PDF 试卷

**① 查看下划线与文字坐标**，据此编写配置：

```bash
python scripts/pdf_strip.py --dump 试卷.pdf
```

**② 执行去答案**（配置示例见 `scripts/pdf_strip.py` 头注释）：

```bash
python scripts/pdf_strip.py strip_config.json
```

**③ 拼版为 A3 横版**：

```bash
python scripts/impose_a3.py 无答案.pdf 无答案-A3横版.pdf
```

### 2️⃣ Word 试卷

**`.docx` 文件**：编写配置后直接运行

```bash
python scripts/docx_strip.py strip_config.json
```

**旧版 `.doc` 文件**：先经 Word COM 转换，再按 `.docx` 流程处理

```powershell
# 1. 转换为 .docx
powershell -File scripts/doc_to_docx.ps1 -Input 试卷.doc -Output 试卷.docx

# 2. 去答案并设 A3 横版
python scripts/docx_strip.py strip_config.json

# 3. （可选）导出 PDF
powershell -File scripts/docx_to_pdf.ps1 -Input 无答案.docx -Output 无答案.pdf
```

## ⚙️ 配置说明

| 配置项 | 格式 / 默认值 | 说明 |
| :--- | :--- | :--- |
| `redact_rects` | `[页索引(从 0), x0, y0, x1, y1]` | 解答段 / 附图擦除矩形，可多项。 |
| `redact_images` | `true` | 矩形内附图随解答一并删除；题干图所在矩形不要列入。 |
| `solution_prefixes` | 解、【解】、答案、【答案】、【解答】、【参考答案】、解析、【解析】 | 解答段前缀列表，可按试卷表述增删。 |
| `title_remove_words` | `["答案"]` | 标题中需要删除的字样。 |
| `a3` | `true` | 将所有节改为 A3 横版；不需要改纸张时设为 `false`。 |

### 📝 输出命名约定

- 无答案 PDF：`<原名去掉“答案”>(无答案).pdf`
- A3 拼版 PDF：`<原名>(无答案)-A3横版.pdf`
- Word 无答案版：`<原名>(无答案).docx`

## ✅ 校验清单

- [ ] 标题中无「答案」字样
- [ ] 填空线上答案全部清空，下划线仍在
- [ ] 选择题选项保留，所选项已清除
- [ ] 解答段、公式、结论、分值标注已删除
- [ ] 解答附图已删，题干原图完好
- [ ] 表格、密封线、得分栏、页码完好
- [ ] A3 横版比例不变、内容无裁切
- [ ] 文字层可检索，且检索不到原答案数字 / 结论

## 📚 参考文档

详细的答案识别规则、边界情况与注意事项，见 [`references/workflow.md`](references/workflow.md)。

<div align="center">

*把标准答案留在卷子上，把空白留给学生。*

</div>
