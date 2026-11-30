---
name: exam-paper-no-answer
description: 把附带标准答案的试卷（PDF、Word .doc/.docx）去除答案，生成学生用无答案版，并排版为可打印的 A3 横版（PDF 两联拼版 / Word 设 A3 横版）。触发场景：试卷去答案、生成空白卷或练习卷、清空填空与解答过程、A3 排版、A3 拼版打印、考试试卷打印版。当用户提到试卷、真题、去答案、无答案版、空白卷、A3 排版、A3 拼版、打印版等时使用。
---

# 试卷去答案A3排版

## Overview

将带答案的考试试卷处理成可直接打印的无答案版：清空填空答案、选择题所选项、解答过程与结论、解答附图，保留题干、电路图、表格与密封线；PDF 版两页并排拼到 A3 横版，Word 版直接设为 A3 横版。

## Pipeline

1. **盘点源卷**：逐页渲染为图片，定位所有答案位置（填空、选项、解答段、解答附图）。
2. **去答案**：
   - PDF → `scripts/pdf_strip.py`（配置 JSON）
   - .docx → `scripts/docx_strip.py`（配置 JSON）
   - 旧版 `.doc` → 先 `scripts/doc_to_docx.ps1` 转 `.docx`，再走 `docx_strip.py`
3. **A3 排版**：
   - PDF 无答案版再过 `scripts/impose_a3.py` 两联并排拼版
   - Word 版 `docx_strip.py` 已内置 A3 横版（420×297 mm）；需要 PDF 时用 `scripts/docx_to_pdf.ps1` 导出
4. **校验**：按 `references/workflow.md` 末尾清单逐项核对。

## Scripts

| 脚本 | 作用 | 环境 |
|---|---|---|
| `scripts/pdf_strip.py` | 自动识别填空下划线并清除线上答案；按矩形擦除解答段/附图；可选标题重写 | Python（PyMuPDF） |
| `scripts/impose_a3.py` | 无答案 PDF 两页并排拼到 A3 横版，保持比例 | Python（PyMuPDF） |
| `scripts/docx_strip.py` | 删除解答段、清除下划线答案 run、移除标题「答案」；设 A3 横版 | Python（python-docx） |
| `scripts/doc_to_docx.ps1` | 旧版 `.doc` 经 Word COM 转 `.docx` | Windows + Word |
| `scripts/docx_to_pdf.ps1` | `.docx` 经 Word COM 导出 PDF | Windows + Word |

## PDF 配置要点

- 先跑 `python pdf_strip.py --dump src.pdf` 查看下划线与文字坐标，再填配置。
- `redact_rects` 每项格式：`[页索引(从 0), x0, y0, x1, y1]`。
- `redact_images: true` 时矩形内附图随解答删除；题干图所在矩形不要列入。
- 标题重写用 `title` 配置：擦除矩形、字号、居中位置、各行文字；`fontfile` 指向系统中文字体（如 Windows 下 `C:/Windows/Fonts/simhei.ttf`）。

## Word 配置要点

- 解答段匹配 `solution_prefixes`（默认：解、【解】、答案、【答案】、【解答】、【参考答案】、解析、【解析】），不同试卷可在配置中增删。
- 下划线 run 即视为内嵌答案；继承格式（`underline=None`）的 run 不按答案处理。
- `a3: true` 时所有节改为 A3 横版；不需要改纸张时设 `false`。

## Reference

答案识别规则、边界情况、输出命名与校验清单见 `references/workflow.md`。
