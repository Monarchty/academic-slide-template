# 模板准备规范、导出设置与维护说明

本文是 `academic-slide-template` Skill 的资源规范，供模板提供者与复用者使用。

## 1. 模板准备规范（输入模板的最低要求）

推荐使用「母版 + 多版式」的真实 PowerPoint 模板（.pptx/.potx），至少具备：

| 页型 | 所需占位符角色 |
|-|-|
| 标题页 | title + subtitle（或 CENTER_TITLE） |
| 内容页 | title + body（BODY/OBJECT/CHART/TABLE 之一即可） |
| 两栏页 | title + 两个 body |
| 图文页 | title + body + picture |
| 小节页 | title（无 body） |

- **必须**：每个版式含真实占位符（非纯文本框）；主题字体与主题色写在 `theme1.xml`（`a:majorFont`/`a:minorFont` 与 `a:clrScheme`）。
- **允许**：DATE/FOOTER/SLIDE_NUMBER 等页脚占位符；它们不影响版式匹配，会被正常继承。
- **禁止**：把内容直接做死在版式上（会导致无法编辑）；使用损坏/空母版的模板。

用 `deck_tool.py inspect <template.pptx>` 可核对版式与占位符指纹。

## 2. 导出与渲染设置

- PDF：LibreOffice `soffice --headless --convert-to pdf`（等价于 office-renderer）。
- PNG 预览：`pdftoppm -png -r 110`（约 110 DPI，用于逐页核对；正式导出可提至 150–200 DPI）。
- 一致性要求：导出 PDF 的**页数与 pptx 页数一致**；每页应有文字、图不丢失；备注不出现在正片（只在备注栏）。

## 3. 字体要求与替换

- 中文：思源黑体（Source Han Sans SC）、微软雅黑、Noto Sans CJK SC。
- 西文：Arial / Helvetica / 主题字体。
- 若主题字体未安装：用 `font-discovery` 找度量相近（同粗细、相近字宽）的替代；在 result.json 的 `changes` 中记录「X→Y，原因：未安装」，并重跑渲染确认无溢出。
- 避免：仅依赖某台机器私有字体；纯红/绿搭配（对比度不足）。

## 4. 限制与已知边界

- 文本溢出估计是启发式（按字号×字宽估算行数），**权威判定以渲染 PNG 与 pdftotext 边界为准**。
- 图片「等比缩放居中」默认**不裁切**（保住坐标轴/图例）；需要满版裁切时在 page_plan 中显式要求并记录。
- 无法读取的 PDF（扫描件无文本层）需 OCR 兜底，且 OCR 结果必须标注为推断、回原文复核关键数字。

## 5. 维护信息

- 版本：脚本 `deck_tool.py` / `verify_contract.py` 与 `SKILL.md` 同版本发布；改动布局规则须同步更新 §10 阶梯表。
- 依赖：Python ≥3.9，python-pptx ≥0.6.21，Pillow；导出需 LibreOffice 与 poppler（pdftotext/pdftoppm）。
- 复跑：`inspect → build → render → check → verify_contract` 五步即可复现同一册；每次运行保留 `deviations.json` 作为版本记录。
